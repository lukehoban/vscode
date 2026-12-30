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
	nextCloudProjectsCommandId,
	parseCloudProjectActivityPage,
	parseCloudProjectInboxEntry,
	parseCloudProjectLibraryPage,
	parseCloudProjectSessionSummary,
	parseCloudProjectSettings,
	sanitizeGitHubUrl,
} from '../../common/cloudProjectsDataModels.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { cloudProjectsPaths } from '../../common/cloudProjectsPaths.js';

interface IRecordedRequest {
	readonly method: string;
	readonly url: string;
	readonly body: unknown;
}

function json(body: unknown, status = 200): Response {
	return new Response(JSON.stringify(body), { status });
}

function createClient(respond: (request: IRecordedRequest, requests: IRecordedRequest[]) => Response | Promise<Response>, delays: number[] = []) {
	const requests: IRecordedRequest[] = [];
	const fetcher: CloudProjectsFetch = async (input, init) => {
		const request: IRecordedRequest = { method: init?.method ?? 'GET', url: String(input).replace('https://api.github.com/takeoff/api/v1/', ''), body: init?.body ? JSON.parse(String(init.body)) : undefined };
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

	test('one malformed entry does not drop the rest of a list', () => {
		const page = parseCloudProjectActivityPage({
			items: [
				{ id: 'a', text: 'First', links: [{ url: 'https://github.com/octo/r/pull/1' }, { url: 'javascript:alert(1)' }, 7] },
				{ id: 5 },
				'nope',
				{ id: 'b', summary: 'Second\u0000 row', issues: [{ url: 'https://github.com/octo/r/issues/2', number: 2 }] },
			],
			nextCursor: 'next',
		});
		assert.deepStrictEqual(page, {
			items: [
				{ activityId: 'a', kind: undefined, text: 'First', sessionId: undefined, createdAt: undefined, links: [{ kind: 'pullRequest', url: 'https://github.com/octo/r/pull/1', title: undefined, number: undefined, repository: undefined }] },
				{ activityId: 'b', kind: undefined, text: 'Second row', sessionId: undefined, createdAt: undefined, links: [{ kind: 'issue', url: 'https://github.com/octo/r/issues/2', title: undefined, number: 2, repository: undefined }] },
			],
			nextCursor: 'next',
		});
	});

	test('only GitHub URLs are exposed for inbox actions and library items', () => {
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

		const library = parseCloudProjectLibraryPage({ outputs: [{ id: 'o', title: 'Out', url: 'https://example.com/x' }], artifacts: [{ artifactId: 'a', name: 'Report', size: 5 }] });
		assert.deepStrictEqual(library.items.map(item => [item.id, item.kind, item.url, item.bytes]), [['o', 'output', undefined, undefined], ['a', 'artifact', undefined, 5]]);
	});

	test('workers are the sessions whose parent is the coordinator', () => {
		const sessions = [
			{ id: 'c1' }, { id: 'w1', navigation: { parentSessionId: 'c1' } }, { id: 'w2', navigation: { parentSessionId: 'c2' } },
		].map(parseCloudProjectSessionSummary).filter(session => !!session);
		assert.deepStrictEqual(filterCoordinatorWorkers(sessions, 'c1').map(session => session.sessionId), ['w1']);
	});

	test('settings accept string or numeric repository identifiers', () => {
		assert.deepStrictEqual(parseCloudProjectSettings({ stopped: true, workerLimit: 2, repositories: [{ repositoryId: 1, autonomy: 'full' }, { repositoryId: '2' }], etag: 'v3' }), {
			stopped: true, workerLimit: 2, memory: undefined, repositories: [{ repositoryId: '1', fullName: undefined, autonomy: 'full' }], version: 'v3',
		});
	});

	test('paths encode identifiers and keep automation endpoints in one place', () => {
		assert.deepStrictEqual([
			cloudProjectsPaths.projectInbox('p/1', 'open'),
			cloudProjectsPaths.sessions('archived', { cursor: 'a b' }),
			cloudProjectsPaths.automationRuns('p', 'a'),
		], ['inbox/projects/p%2F1?state=open', 'sessions?view=archived&cursor=a%20b', 'repositories/p/automations/a/runs']);
	});

	test('activity paging follows nextCursor even when a page exceeds the limit', async () => {
		const { client, requests } = createClient(request => request.url.includes('cursor=c2')
			? json({ items: [{ id: '4', text: 'd' }] })
			: request.url.includes('cursor=c1')
				? json({ items: [{ id: '3', text: 'c' }], nextCursor: 'c2' })
				: json({ items: [{ id: '1', text: 'a' }, { id: '2', text: 'b' }, { id: 'x', text: 'extra' }], nextCursor: 'c1' }));
		const rows = await client.listActivityRows('p', { limit: 1 });
		assert.deepStrictEqual({ ids: rows.map(row => row.activityId), urls: requests.map(request => request.url) }, {
			ids: ['1', '2', 'x', '3', '4'],
			urls: ['projects/p/activity?limit=1', 'projects/p/activity?limit=1&cursor=c1', 'projects/p/activity?limit=1&cursor=c2'],
		});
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
		const result = await client.respondToInboxEntry('i', 'yes');
		assert.deepStrictEqual({ delays, settled: result.settled, released: result.released }, { delays: [2000, 4000, 8000], settled: true, released: false });
	});

	test('an answer that is never applied reports unsettled, and a released item is reported as released', async () => {
		const delays: number[] = [];
		const open = createClient(request => request.method === 'POST' ? json({}, 202) : json({ id: 'i', state: 'open' }), delays);
		const unsettled = await open.client.respondToInboxEntry('i', 'yes');
		const released = await createClient(request => request.method === 'POST' ? json({}, 202) : json({ id: 'i', state: 'released' })).client.respondToInboxEntry('i', 'yes');
		assert.deepStrictEqual({ delays, unsettled: unsettled.settled, released: released.released }, { delays: [2000, 4000, 8000, 16000], unsettled: false, released: true });
	});

	test('inbox_delivery_failed is a definite refusal that is neither retried nor polled', async () => {
		const { client, requests } = createClient(() => json({ error: { code: 'inbox_delivery_failed', message: 'No.' } }, 503));
		await assert.rejects(client.respondToInboxEntry('i', 'yes', { commandId: 'one' }), (error: unknown) => {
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
			['PUT', 'projects/p/worker-limit', { commandId: 'c', workerLimit: 4 }],
		]);
	});

	test('archiving a running session cancels it first', async () => {
		const { client, requests } = createClient(() => json({ status: 'accepted' }));
		await client.archiveSession({ sessionId: 's', activeTurnId: 't' });
		await client.archiveSession({ sessionId: 'idle', status: 'completed' });
		assert.deepStrictEqual(requests.map(request => request.url), ['sessions/s/commands', 'sessions/s/archive', 'sessions/idle/archive']);
	});

	test('stopping cancels running sessions and resends the identical request after project_stop_incomplete', async () => {
		let stopAttempts = 0;
		const { client, requests } = createClient(request => {
			if (request.url.endsWith('/stop') && ++stopAttempts <= 2) {
				return json({ error: { code: 'project_stop_incomplete', message: 'Still stopping.' } }, 503);
			}
			return json({ status: 'accepted' });
		});
		await client.stopProject('p', { runningSessionIds: ['s1'], commandId: 'stop-1' });
		const stops = requests.filter(request => request.url.endsWith('/stop'));
		assert.deepStrictEqual({ first: requests[0].url, stops: stops.length, identical: stops.every(stop => JSON.stringify(stop.body) === JSON.stringify(stops[0].body)), body: stops[0].body }, {
			first: 'sessions/s1/commands', stops: 3, identical: true, body: { commandId: 'stop-1', stopped: true },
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
		await client.cancelSession('s', { commandId: 'c2' });
		assert.deepStrictEqual(requests.map(request => request.body), [{ commandId: 'c1', kind: 'send', payload: { text: 'hi' } }, { commandId: 'c2', kind: 'cancel', payload: {} }]);
	});

	test('worker sessions are listed through the coordinator filter across paged sessions', async () => {
		const { client } = createClient(request => request.url.includes('cursor=n')
			? json({ sessions: [{ id: 'w2', navigation: { parentSessionId: 'c' } }] })
			: json({ sessions: [{ id: 'w1', navigation: { parentSessionId: 'c' } }, { id: 'o', navigation: { parentSessionId: 'other' } }], nextCursor: 'n' }));
		assert.deepStrictEqual((await client.listCoordinatorWorkers('c')).map(session => session.sessionId), ['w1', 'w2']);
	});

	test('the mock data client mirrors the service surface', async () => {
		const mock = new CloudProjectsMockDataClient();
		const [workers, inbox] = await Promise.all([mock.listCoordinatorWorkers('session-coordinator'), mock.listInboxEntries('project-aster', 'open')]);
		await mock.archiveSession({ sessionId: 'session-review', activeTurnId: 'turn-1' });
		assert.deepStrictEqual({
			workers: workers.map(worker => worker.sessionId),
			inbox: inbox.items.map(item => item.itemId),
			activeAfterArchive: (await mock.listCoordinatorWorkers('session-coordinator')).map(worker => worker.sessionId),
		}, { workers: ['session-review', 'session-tests'], inbox: ['inbox-question', 'inbox-review'], activeAfterArchive: ['session-tests'] });
	});
});
