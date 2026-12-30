/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiClient, type CloudProjectsFetch } from '../../common/cloudProjectsApi.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { CloudProjectsDataClient } from '../../common/cloudProjectsDataClient.js';
import {
	filterCoordinatorWorkers,
	isCloudProjectsInboxDeliveryFailed,
	isCloudProjectsPreconditionFailed,
	isCloudProjectsSessionEtagConflict,
	canReplyToCloudProjectInboxEntry,
	createCloudProjectInboxSelectedAnswer,
	getCloudProjectInboxResponses,
	nextCloudProjectsCommandId,
	parseCloudProjectsInboxSummary,
	parseCloudProjectInboxEntry,
	parseCloudProjectSessionSummary,
	parseCloudProjectSettings,
	parseCloudProjectStopState,
	parseCloudProjectsEnvironments,
	parseCloudProjectWorkerLimit,
	sanitizeGitHubUrl,
} from '../../common/cloudProjectsDataModels.js';
import { getCloudProjectSessionRepositoryName } from '../../common/cloudProjectsActivity.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { cloudProjectsPaths } from '../../common/cloudProjectsPaths.js';
import { toCloudProjectsWriteOutcome } from '../../common/cloudProjectsViewModelBase.js';

interface IRecordedRequest {
	readonly method: string;
	readonly url: string;
	readonly body: unknown;
	readonly headers?: Readonly<Record<string, string>>;
}

function json(body: unknown, status = 200): Response {
	return new Response(JSON.stringify(body), { status });
}

function createClient(respond: (request: IRecordedRequest, requests: IRecordedRequest[]) => Response | Promise<Response>, delays: number[] = []) {
	const requests: IRecordedRequest[] = [];
	const fetcher: CloudProjectsFetch = async (input, init) => {
		const request: IRecordedRequest = { method: init?.method ?? 'GET', url: String(input).replace('https://api.github.com/takeoff/api/v1/', ''), body: init?.body ? JSON.parse(String(init.body)) : undefined, headers: Object.fromEntries(new Headers(init?.headers).entries()) };
		requests.push(request);
		return respond(request, requests);
	};
	let nextId = 0;
	const client = new CloudProjectsDataClient(new CloudProjectsApiClient(async () => 'token', fetcher), {
		delay: async milliseconds => { delays.push(milliseconds); },
		createCommandId: () => `command-${++nextId}`,
	});
	return { client, requests };
}

suite('Cloud Projects data layer', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('only GitHub URLs are exposed for inbox actions', () => {
		assert.deepStrictEqual([
			sanitizeGitHubUrl('https://github.com/octo/r/pull/1'),
			sanitizeGitHubUrl('http://github.com/octo/r'),
			sanitizeGitHubUrl('https://github.com.evil.example/x'),
			sanitizeGitHubUrl('https://user:pw@github.com/x'),
		], ['https://github.com/octo/r/pull/1', undefined, undefined, undefined]);

		const entry = parseCloudProjectInboxEntry({
			id: 'i1', type: 'review', state: 'open', title: 'Review', actions: [
				{ kind: 'merge', url: 'https://github.com/octo/r/pull/1' },
				{ kind: 'approve', url: 'https://evil.example/x' },
			],
		});
		assert.deepStrictEqual(entry?.actions, [{ kind: 'merge', url: 'https://github.com/octo/r/pull/1' }]);
	});

	test('workers are the sessions whose parent is the coordinator', () => {
		const sessions = [
			{ id: 'c1' }, { id: 'w1', navigation: { parentSessionId: 'c1' } }, { id: 'w2', navigation: { parentSessionId: 'c2' } },
		].map(parseCloudProjectSessionSummary).filter(session => !!session);
		assert.deepStrictEqual(filterCoordinatorWorkers(sessions, 'c1').map(session => session.sessionId), ['w1']);
	});

	test('settings accept string or numeric repository identifiers', () => {
		assert.deepStrictEqual(parseCloudProjectSettings({ stopped: true, workerLimit: 2, repositories: [{ repositoryId: 1, autonomy: 'full' }, { repositoryId: '2' }], etag: 'v3' }), {
			stopped: true, autonomy: undefined, factoryAutonomy: undefined, effectiveAutonomy: undefined, effectiveFactoryAutonomy: undefined, readOnlyReason: undefined, workerLimit: 2, memory: undefined,
			repositories: [{ repositoryId: '1', fullName: undefined, autonomy: 'full', factoryAutonomy: undefined, effectiveAutonomy: undefined, effectiveFactoryAutonomy: undefined, etag: undefined }, { repositoryId: '2', fullName: undefined, autonomy: undefined, factoryAutonomy: undefined, effectiveAutonomy: undefined, effectiveFactoryAutonomy: undefined, etag: undefined }], version: 'v3',
		});
	});

	test('paths encode identifiers and keep automation endpoints in one place', () => {
		assert.deepStrictEqual([
			cloudProjectsPaths.projectInbox('p/1', 'open'),
			cloudProjectsPaths.sessions('archived', { cursor: 'a b' }),
			cloudProjectsPaths.automationRuns('p', 'a'),
		], ['inbox/projects/p%2F1?state=open', 'sessions?view=archived&cursor=a%20b', 'repositories/p/automations/a/runs']);
	});

	test('an accepted answer is re-read at 2, 4, 8 and 16 seconds until resolved', async () => {
		const delays: number[] = [];
		let reads = 0;
		const { client } = createClient(request => {
			if (request.method === 'POST') {
				return json({}, 202);
			}
			return json({ id: 'i', state: ++reads < 3 ? 'open' : 'resolved' });
		}, delays);
		const result = await client.respondToInboxEntry('i', 'r', 'accept');
		assert.deepStrictEqual({ delays, settled: result.settled, released: result.released }, { delays: [2000, 4000, 8000], settled: true, released: false });
	});

	test('an answer that is never applied reports unsettled, and a released item is reported as released', async () => {
		const delays: number[] = [];
		const open = createClient(request => request.method === 'POST' ? json({}, 202) : json({ id: 'i', state: 'open' }), delays);
		const unsettled = await open.client.respondToInboxEntry('i', 'r', 'accept');
		const released = await createClient(request => request.method === 'POST' ? json({}, 202) : json({ id: 'i', state: 'open', released: { code: 'x' } })).client.respondToInboxEntry('i', 'r', 'accept');
		assert.deepStrictEqual({ delays, unsettled: unsettled.settled, released: released.released }, { delays: [2000, 4000, 8000, 16000], unsettled: false, released: true });
	});

	test('inbox_delivery_failed is a definite refusal that is neither retried nor polled', async () => {
		const { client, requests } = createClient(() => json({ error: { code: 'inbox_delivery_failed', message: 'No.' } }, 503));
		await assert.rejects(client.respondToInboxEntry('i', 'r', 'accept', { commandId: 'one' }), (error: unknown) => {
			assert.ok(isCloudProjectsInboxDeliveryFailed(error));
			assert.strictEqual(nextCloudProjectsCommandId('one', error, () => 'two'), 'two');
			return true;
		});
		assert.strictEqual(requests.length, 1);
	});

	test('an unknown outcome keeps the command id and a 412 is recognized', async () => {
		const unknown = new CloudProjectsApiError('x', 'unknown_outcome', undefined, true);
		const { client } = createClient(() => json({ error: { code: 'precondition_failed', message: 'Stale.' } }, 412));
		await assert.rejects(client.setMemory('p', 'm', { version: 'v1' }), (error: unknown) => isCloudProjectsPreconditionFailed(error));
		assert.strictEqual(nextCloudProjectsCommandId('one', unknown, () => 'two'), 'one');
	});

	test('versioned writes send the version', async () => {
		const { client, requests } = createClient(() => json({ runId: 'r' }));
		await client.setWorkerLimit('p', 4, { version: 'v9', commandId: 'c' });
		assert.deepStrictEqual(requests.map(request => [request.method, request.url, request.body]), [
			['PUT', 'projects/p/worker-limit', { commandId: 'c', limit: 4 }],
		]);
	});

	test('settings writes send the contract bodies and If-Match only when there is a version', async () => {
		const { client, requests } = createClient(() => json({}));
		await client.setMemory('p', 'notes', { version: 'm1', commandId: 'c1' });
		await client.setMemory('p', 'notes', { version: '', commandId: 'c1' });
		await client.setMemory('p', 'notes', { version: '"q"', commandId: 'c1' });
		await client.setProjectAutonomy('p', { autonomy: 'L3', factoryAutonomy: null }, { version: 'v1', commandId: 'c2' });
		await client.setRepositoryAutonomy('p', 'r', { autonomy: 'L2' }, { version: 'r1', commandId: 'c3' });
		await client.setAccountSettings({ dailyWorkerCap: 5, needsYouCap: 2 }, { commandId: 'c4' });
		await client.setEnabledEnvironments(['e1'], 4);
		assert.deepStrictEqual(requests.map(request => [request.method, request.url, request.body, request.headers?.['if-match']]), [
			['PUT', 'projects/p/memory', { commandId: 'c1', text: 'notes' }, '"m1"'],
			['PUT', 'projects/p/memory', { commandId: 'c1', text: 'notes' }, undefined],
			['PUT', 'projects/p/memory', { commandId: 'c1', text: 'notes' }, '"q"'],
			['PUT', 'projects/p/settings', { commandId: 'c2', autonomy: 'L3', factoryAutonomy: null }, '"v1"'],
			['PUT', 'projects/p/repositories/r/autonomy', { commandId: 'c3', autonomy: 'L2' }, '"r1"'],
			['PUT', 'settings', { commandId: 'c4', expectedETag: '', dailyWorkerCap: 5, needsYouCap: 2 }, undefined],
			['PUT', 'environments/enabled', { expectedGeneration: 4, ids: ['e1'] }, undefined],
		]);
	});

	test('archiving a running session cancels it first', async () => {
		const { client, requests } = createClient(() => json({ status: 'applied' }));
		await client.archiveSession({ sessionId: 's', activeTurnId: 't' });
		await client.archiveSession({ sessionId: 'idle', status: 'completed' });
		assert.deepStrictEqual(requests.map(request => request.url), ['sessions/s/commands', 'sessions/s/archive', 'sessions/idle/archive']);
	});

	test('stopping cancels running sessions and resends the identical request after project_stop_incomplete', async () => {
		let stopAttempts = 0;
		const { client, requests } = createClient(request => {
			if (request.url.startsWith('sessions?')) {
				return json({ sessions: [{ id: 's1', activeTurnId: 't1' }] });
			}
			if (request.url.endsWith('/stop') && ++stopAttempts <= 2) {
				return json({ error: { code: 'project_stop_incomplete', message: 'Still stopping.' } }, 503);
			}
			return request.method === 'GET' ? json({ session: { activeTurnId: 't1' } }) : json({ status: 'accepted' });
		});
		await client.stopProject('p', { runningSessionIds: ['s1'], commandId: 'stop-1' });
		const stops = requests.filter(request => request.url.endsWith('/stop'));
		assert.deepStrictEqual({ first: requests[1].url, cancel: requests[1].body, stops: stops.length, identical: stops.every(stop => JSON.stringify(stop.body) === JSON.stringify(stops[0].body)), body: stops[0].body }, {
			first: 'sessions/s1/commands', cancel: { commandId: (requests[1].body as { commandId: string }).commandId, kind: 'cancel', payload: { turnId: 't1' } }, stops: 3, identical: true, body: { commandId: 'stop-1', stopped: true },
		});
	});

	test('resuming resends the identical request after project_resume_incomplete and a stop conflict is surfaced', async () => {
		let attempts = 0;
		const { client, requests } = createClient(request => request.url.endsWith('/stop') && (request.body as { stopped?: boolean } | undefined)?.stopped === false && ++attempts < 2
			? json({ error: { code: 'project_resume_incomplete', message: 'x' } }, 503)
			: (request.body as { stopped?: boolean } | undefined)?.stopped === true ? json({ error: { code: 'project_stop_conflict', message: 'x' } }, 409) : json({}));
		await client.resumeProject('p', { commandId: 'r1' });
		const conflict = await client.stopProject('p', { commandId: 's1' }).then(() => undefined, error => (error as { code?: string }).code);
		assert.deepStrictEqual({ bodies: requests.map(request => request.body), conflict, headers: requests.every(request => request.method === 'PUT') }, {
			bodies: [{ commandId: 'r1', stopped: false }, { commandId: 'r1', stopped: false }, { commandId: 's1', stopped: true }], conflict: 'project_stop_conflict', headers: true,
		});
	});

	test('commands use kind and payload', async () => {
		const { client, requests } = createClient(() => json({ status: 'accepted' }));
		await client.sendSessionMessage('s', 'hi', { commandId: 'c1' });
		await client.cancelSession('s', { commandId: 'c2', turnId: 't1' });
		assert.deepStrictEqual(requests.map(request => request.body), [{ commandId: 'c1', kind: 'send', payload: { text: 'hi' } }, { commandId: 'c2', kind: 'cancel', payload: { turnId: 't1' } }]);
	});

	test('cancel reads the active turn when none is given and sends nothing when there is none', async () => {
		let activeTurnId: string | null = 't9';
		const { client, requests } = createClient(request => request.method === 'GET' ? json({ session: { activeTurnId } }) : json({ status: 'accepted' }));
		await client.cancelSession('s', { commandId: 'c1' });
		activeTurnId = null;
		const idle = await client.cancelSession('s', { commandId: 'c2' });
		assert.deepStrictEqual({ writes: requests.filter(request => request.method !== 'GET').map(request => request.body), idle: idle.status }, { writes: [{ commandId: 'c1', kind: 'cancel', payload: { turnId: 't9' } }], idle: 'no_active_turn' });
	});

	test('a refused cancel blocks archiving', async () => {
		const { client, requests } = createClient(request => request.method === 'GET' ? json({ session: { activeTurnId: request.url.includes('busy') ? 'turn-9' : null } }) : json({ status: 'refused' }));
		const busy = await client.cancelSession('busy', { commandId: 'c' });
		const archived = await client.archiveSession({ sessionId: 'busy', activeTurnId: 'turn-9' }).then(() => 'archived', () => 'blocked');
		assert.deepStrictEqual({ busy: busy.status, archived, posts: requests.filter(r => r.method === 'POST').map(r => [r.url, r.body]) }, {
			busy: 'refused', archived: 'blocked',
			posts: [['sessions/busy/commands', { commandId: 'c', kind: 'cancel', payload: { turnId: 'turn-9' } }], ['sessions/busy/commands', { commandId: 'command-1', kind: 'cancel', payload: { turnId: 'turn-9' } }]],
		});
	});

	test('snoozing sends only the time and answers are omitted when empty', async () => {
		const { client, requests } = createClient(() => json({ id: 'i', state: 'snoozed' }));
		await client.snoozeInboxEntry('i', '2999-01-01T00:00:00Z').catch(() => undefined);
		await client.snoozeInboxEntry('i', null);
		await client.respondToInboxEntry('i', 'r', 'decline', { commandId: 'c', answers: {} });
		assert.deepStrictEqual(requests.filter(r => r.method !== 'GET').map(r => [r.url, r.body]), [
			['inbox/i/snooze', { until: null }],
			['inbox/i/response', { commandId: 'c', requestId: 'r', response: 'decline' }],
		]);
	});

	test('workers come from the project route, follow its cursor and read nested session fields', async () => {
		const { client, requests } = createClient(request => request.url.includes('cursor=n')
			? json({ workers: [{ id: 'w2', session: { title: 'Two', status: 'idle' } }] })
			: json({ workers: [{ id: 'w1', repositoryId: 7, session: { title: 'One', status: 'working', createdAt: 'c1', updatedAt: 'u1', activeTurnId: 't', navigation: { parentSessionId: 'c' } } }], nextCursor: 'n' }));
		assert.deepStrictEqual({
			list: await client.listProjectWorkers({ projectId: 'p' }),
			urls: requests.map(request => request.url),
		}, {
			list: {
				complete: true,
				workers: [
					{ sessionId: 'w1', projectId: undefined, title: 'One', status: 'working', activeTurnId: 't', archived: undefined, parentSessionId: 'c', repositoryId: '7', createdAt: 'c1', updatedAt: 'u1' },
					{ sessionId: 'w2', projectId: undefined, title: 'Two', status: 'idle', activeTurnId: undefined, archived: undefined, parentSessionId: undefined, repositoryId: undefined, createdAt: undefined, updatedAt: undefined },
				],
			},
			urls: ['projects/p/workers', 'projects/p/workers?cursor=n'],
		});
	});

	test('a list cut short by a failed later page or a repeated cursor is reported as incomplete, not as complete', async () => {
		const failing = createClient(request => request.url.includes('cursor=') ? json({ error: { code: 'x', message: 'm' } }, 500) : json({ workers: [{ id: 'w1' }], nextCursor: 'n' }), [0, 0, 0, 0]);
		const looping = createClient(() => json({ workers: [{ id: 'w1' }], nextCursor: 'n' }));
		assert.deepStrictEqual({
			failed: (await failing.client.listProjectWorkers({ projectId: 'p' })).complete,
			looping: (await looping.client.listProjectWorkers({ projectId: 'p' })).complete,
		}, { failed: false, looping: false });
	});

	test('a failed first page fails the read, and the archived list is a filtered account read made only on request', async () => {
		const failing = createClient(() => json({ error: { code: 'x', message: 'm' } }, 404));
		const archived = createClient(() => json({ sessions: [{ id: 'a', navigation: { parentSessionId: 'c' } }, { id: 'o', navigation: { parentSessionId: 'other' } }] }));
		assert.deepStrictEqual({
			failed: await failing.client.listProjectWorkers({ projectId: 'p' }).then(() => 'read', () => 'failed'),
			archived: (await archived.client.listProjectWorkers({ projectId: 'p', coordinatorSessionId: 'c', view: 'archived' })).workers.map(worker => worker.sessionId),
			url: archived.requests.map(request => request.url),
		}, { failed: 'failed', archived: ['a'], url: ['sessions?view=archived'] });
	});

	test('reads made at the same time share one request', async () => {
		const { client, requests } = createClient(() => json({ workers: [] }));
		await Promise.all([client.listProjectWorkers({ projectId: 'p' }), client.listProjectWorkers({ projectId: 'p' }), client.getInboxSummary(), client.getInboxSummary()]);
		await client.listProjectWorkers({ projectId: 'p' });
		assert.deepStrictEqual(requests.map(request => request.url), ['projects/p/workers', 'inbox', 'projects/p/workers']);
	});

	test('a minute of tree refreshes reads one workers route per project, however many sessions the account has', async () => {
		const projects = ['a', 'b', 'c'];
		const { client, requests } = createClient(() => json({ workers: [] }));
		// A fake clock: the tree refreshes every 30 s, and the children of every project are read each time.
		let now = 0;
		while (now < 60_000) {
			await Promise.all(projects.map(projectId => client.listProjectWorkers({ projectId })));
			now += 30_000;
		}
		assert.deepStrictEqual({ requestsPerMinute: requests.length, accountSessionReads: requests.filter(request => request.url.startsWith('sessions')).length }, { requestsPerMinute: 6, accountSessionReads: 0 });
	});

	test('fields as the live service returns them are read: no environment generation, a limit that is unset, a stop without a time', () => {
		assert.deepStrictEqual({
			environments: parseCloudProjectsEnvironments({ environments: [{ id: 'e', name: 'Laptop', kind: 'user-local', status: 'online' }] }),
			unsetLimit: parseCloudProjectWorkerLimit({ default: 3, effective: 3, source: 'default', limit: null, etag: 'w1' }),
			setLimit: parseCloudProjectWorkerLimit({ default: 3, effective: 5, source: 'project', limit: 5 }),
			stop: parseCloudProjectStopState({ updatedAt: 'u', etag: 'e1', automationsPaused: true, enforces: true }),
			notStopped: parseCloudProjectStopState({ updatedAt: 'u', automationsPaused: false, enforces: false }),
		}, {
			environments: { environments: [{ environmentId: 'e', name: 'Laptop', enabled: undefined, kind: 'user-local', status: 'online' }], generation: undefined, statusUnavailable: undefined },
			unsetLimit: { workerLimit: undefined, maxWorkerLimit: undefined, defaultLimit: 3, effectiveLimit: 3, source: 'default', version: 'w1' },
			setLimit: { workerLimit: 5, maxWorkerLimit: undefined, defaultLimit: 3, effectiveLimit: 5, source: 'project', version: undefined },
			stop: { stopped: false, stoppedAt: undefined, updatedAt: 'u', automationsPaused: true, enforces: true, version: 'e1' },
			notStopped: { stopped: false, stoppedAt: undefined, updatedAt: 'u', automationsPaused: false, enforces: false, version: undefined },
		});
	});

	test('a session that reports only a repository identifier gets its name from the project repositories', () => {
		const repositories = [{ repositoryId: '7', fullName: 'octo/aster' }];
		assert.deepStrictEqual([
			getCloudProjectSessionRepositoryName({ repositoryId: '7' }, repositories),
			getCloudProjectSessionRepositoryName({ repositoryId: '8' }, repositories),
			getCloudProjectSessionRepositoryName({ repositoryId: '7', repositoryFullName: 'octo/other' }, repositories),
		], ['octo/aster', undefined, 'octo/other']);
	});

	test('the mock data client mirrors the service surface', async () => {
		const mock = new CloudProjectsMockDataClient();
		const [workers, inbox] = await Promise.all([mock.listProjectWorkers({ projectId: 'project-aster', coordinatorSessionId: 'session-coordinator' }).then(list => list.workers), mock.listInboxEntries('project-aster', 'open')]);
		await mock.archiveSession({ sessionId: 'session-review', activeTurnId: 'turn-1' });
		assert.deepStrictEqual({
			workers: workers.map(worker => worker.sessionId),
			inbox: inbox.items.map(item => item.itemId),
			activeAfterArchive: (await mock.listProjectWorkers({ projectId: 'project-aster' })).workers.map(worker => worker.sessionId),
		}, { workers: ['session-review', 'session-tests'], inbox: ['inbox-question', 'inbox-review'], activeAfterArchive: ['session-tests'] });
	});

	test('a response carries the request id, the encoded answers and a command id', async () => {
		const { client, requests } = createClient(() => json({ id: 'i', state: 'resolved' }));
		await client.respondToInboxEntry('i', 'req-1', 'accept', { answers: createCloudProjectInboxSelectedAnswer('q', 'a'), dontAskAgain: true });
		assert.deepStrictEqual(requests.map(request => [request.method, request.url, request.body]), [
			['POST', 'inbox/i/response', { commandId: 'command-1', requestId: 'req-1', response: 'accept', answers: { q: { state: 'submitted', value: { kind: 'selected', value: 'a' } } } }],
		]);
	});

	test('non-open inbox states send no paging parameters and null lists are empty', async () => {
		const { client, requests } = createClient(() => json({ items: null }));
		const open = await client.listInboxEntries('p', 'open', { limit: 500, cursor: 'c' });
		const resolved = await client.listInboxEntries('p', 'resolved', { limit: 5, cursor: 'c' });
		assert.deepStrictEqual({ urls: requests.map(request => request.url), open: open.items, resolved: resolved.items }, {
			urls: ['inbox/projects/p?state=open&limit=100&cursor=c', 'inbox/projects/p?state=resolved'], open: [], resolved: [],
		});
	});

	test('the inbox summary feeds counts and a null project list is empty', () => {
		assert.deepStrictEqual({
			summary: parseCloudProjectsInboxSummary({ projects: [{ projectId: 'p', open: 2, snoozed: 1, version: 'v1', wakeAt: '2025-01-01T00:00:00Z' }, { open: 1 }] }).projects,
			empty: parseCloudProjectsInboxSummary({ projects: null }).projects,
		}, {
			summary: [{ projectId: 'p', open: 2, snoozed: 1, version: 'v1', wakeAt: '2025-01-01T00:00:00Z', updatedAt: undefined }], empty: [],
		});
	});

	test('snooze sends a command id only while the inbox allows it, and "don\'t ask again" only with decline or cancel when seen', async () => {
		const sent: unknown[] = [];
		let flags: Record<string, boolean> = {};
		const { client } = createClient(request => {
			if (request.method === 'GET' && request.url === 'inbox') {
				return json({ projects: [], ...flags });
			}
			if (request.method === 'POST') {
				sent.push(request.body);
			}
			return json({ id: 'i', state: request.method === 'POST' ? 'resolved' : 'open' });
		});
		const until = new Date(Date.now() + 3600_000).toISOString();
		await client.snoozeInboxEntry('i', until);
		await client.respondToInboxEntry('i', 'r', 'decline', { dontAskAgain: true });
		flags = { snoozeCommands: true, seen: true };
		await client.getInboxSummary();
		await client.snoozeInboxEntry('i', until, { commandId: 'c1' });
		await client.respondToInboxEntry('i', 'r', 'decline', { dontAskAgain: true, commandId: 'c2' });
		await client.respondToInboxEntry('i', 'r', 'accept', { dontAskAgain: true, commandId: 'c3' });
		assert.deepStrictEqual(sent, [
			{ until },
			{ commandId: 'command-1', requestId: 'r', response: 'decline' },
			{ commandId: 'c1', until },
			{ commandId: 'c2', requestId: 'r', response: 'decline', dontAskAgain: true },
			{ commandId: 'c3', requestId: 'r', response: 'accept' },
		]);
	});

	test('a released item counts only when it is open again and no longer answering', async () => {
		const poll = (item: object) => createClient(request => request.method === 'POST' ? json({}, 202) : json(item));
		const answering = await poll({ id: 'i', state: 'open', answering: { response: 'accept' }, released: { code: 'x' } }).client.respondToInboxEntry('i', 'r', 'accept');
		const released = await poll({ id: 'i', state: 'open', released: { code: 'x' } }).client.respondToInboxEntry('i', 'r', 'accept');
		assert.deepStrictEqual({ answering: answering.settled, released: [released.settled, released.released] }, { answering: false, released: [true, true] });
	});

	test('replies are normalized and snoozes validated before any request', async () => {
		const { client, requests } = createClient(() => json({ id: 'i', state: 'snoozed' }));
		await client.replyToInboxEntry('i', '  hello\r\nworld ');
		await assert.rejects(client.replyToInboxEntry('i', '   '));
		await assert.rejects(client.replyToInboxEntry('i', 'x'.repeat(2001)));
		await assert.rejects(client.snoozeInboxEntry('i', new Date(Date.now() + 60 * 24 * 3600 * 1000).toISOString()));
		assert.deepStrictEqual(requests.map(request => request.body), [{ commandId: 'command-1', text: 'hello\nworld' }]);
	});

	test('an item that cannot be answered or replied to is detected', () => {
		assert.deepStrictEqual({
			reviewResponses: getCloudProjectInboxResponses({ kind: 'review' }),
			taskResponses: getCloudProjectInboxResponses({ kind: 'task' }),
			sessionRequest: canReplyToCloudProjectInboxEntry({ source: 'session_request', sessionId: 's' }),
			noSession: canReplyToCloudProjectInboxEntry({ source: 'x' }),
			ok: canReplyToCloudProjectInboxEntry({ source: 'x', sessionId: 's' }),
		}, { reviewResponses: ['decline', 'cancel'], taskResponses: ['accept', 'decline', 'cancel'], sessionRequest: false, noSession: false, ok: true });
	});

	test('an accepted cancel is only queued: archiving waits for its receipt and skips the archive when it stays unknown', async () => {
		const receipts = [json({ status: 'accepted' }), json({ status: 'delivered' })];
		const queued = createClient(request => request.url.endsWith('/commands') ? json({ status: 'accepted' }) : request.url.startsWith('commands/') ? receipts.shift()! : json({}));
		await queued.client.archiveSession({ sessionId: 's', activeTurnId: 't' });
		const stuck = createClient(request => request.url.endsWith('/commands') ? json({ status: 'accepted' }) : request.url.startsWith('commands/') ? json({ status: 'accepted' }) : json({}));
		const outcome = await stuck.client.archiveSession({ sessionId: 's', activeTurnId: 't' }).then(() => 'archived', (error: CloudProjectsApiError) => error.code);
		assert.deepStrictEqual({
			archivedAfterDelivery: queued.requests.some(request => request.url === 'sessions/s/archive'),
			outcome,
			archivedWhenUnknown: stuck.requests.some(request => request.url === 'sessions/s/archive'),
		}, { archivedAfterDelivery: true, outcome: 'cancel_unconfirmed', archivedWhenUnknown: false });
	});

	test('only a 409 without a code or session_etag_conflict is a stale session', () => {
		const error = (code: string) => new CloudProjectsApiError('x', code, 409, false);
		assert.deepStrictEqual([error('session_etag_conflict'), error(''), error('session_archived'), error('session_stopped')].map(isCloudProjectsSessionEtagConflict), [true, true, false, false]);
		assert.deepStrictEqual(['session_archived', 'session_stopped', 'other'].map(code => toCloudProjectsWriteOutcome(error(code)).kind), ['failed', 'failed', 'failed']);
	});

	test('archiving cancels a running turn first, then sends archived: true; rename validates the title', async () => {
		const { client, requests } = createClient(request => json(request.url.endsWith('/commands') ? { status: 'applied' } : {}));
		await client.archiveSession({ sessionId: 's', activeTurnId: 't' });
		await assert.rejects(client.renameSession('s', ''));
		await client.renameSession('s', '  New  ');
		assert.deepStrictEqual(requests.map(request => [request.url, request.body]), [
			['sessions/s/commands', { commandId: 'command-1', kind: 'cancel', payload: { turnId: 't' } }],
			['sessions/s/archive', { commandId: 'command-2', archived: true }],
			['sessions/s/rename', { commandId: 'command-3', title: 'New' }],
		]);
	});
});
