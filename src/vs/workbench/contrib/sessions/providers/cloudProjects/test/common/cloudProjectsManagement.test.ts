/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import type { ICloudProject } from '../../common/cloudProjects.js';
import { getRecentCloudProjects, parseCloudProjectIdList, recordOpenedCloudProject, sortPinnedCloudProjectsFirst, togglePinnedCloudProject } from '../../common/cloudProjectsPins.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { CloudProjectsApiClient, type CloudProjectsFetch } from '../../common/cloudProjectsApi.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { cloudProjectFallbackIcon, cloudProjectIcon, sanitizeCloudProjectColor } from '../../common/cloudProjectsAppearance.js';
import { CloudProjectAutonomy, canRemoveCloudProjectRepository, CloudProjectsManagementClient, CloudProjectsMockManagement, parseCloudProjectRepositorySearchPage } from '../../common/cloudProjectsManagement.js';
import { getCloudProjectDefaultAutonomy } from '../../common/cloudProjectsAutonomy.js';
import { CloudProjectsMockSharedClient, CloudProjectsSharedChatBackend, parseCloudProjectsSharedProject } from '../../common/cloudProjectsShared.js';
import { describeCloudProjectCreateError } from '../../common/cloudProjectsCreateFlow.js';
import { CloudProjectCondition, CloudProjectsModel, getCloudProjectActionAvailability, getCloudProjectCondition } from '../../common/cloudProjectsModel.js';
import { CloudProjectsWriteStatus, runCloudProjectsWrite, type ICloudProjectsWriteUi } from '../../common/cloudProjectsWriteRunner.js';

const project = (projectId: string, extra: Record<string, unknown> = {}) => ({
	projectId,
	name: projectId,
	createdAt: '2025-01-01T00:00:00Z',
	updatedAt: '2025-01-01T00:00:00Z',
	repositories: { mode: 'selected', repositories: [{ repositoryId: 1, fullName: 'octo/a' }, { repositoryId: 2, fullName: 'octo/b' }] },
	...extra,
});

function json(value: unknown, init: ResponseInit = { status: 200 }): Response {
	return new Response(JSON.stringify(value), init);
}

suite('Cloud Projects project management', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('lists projects without orchestrators and shared projects separately', async () => {
		const requests: string[] = [];
		const fetcher: CloudProjectsFetch = async input => {
			requests.push(String(input));
			return String(input).endsWith('/multiplayer/projects')
				? json({ projects: [{ id: 'shared-1', name: 'Shared', owner: { id: 1, login: 'ann' }, repositories: [], createdAt: '2025-01-01T00:00:00Z' }] })
				: json({ writable: false, projects: [project('mine-1'), project('hidden', { orchestrator: true })] });
		};
		const client = new CloudProjectsManagementClient(new CloudProjectsApiClient(async () => 'token', fetcher), new CloudProjectsMockDataClient());

		const index = await client.listProjects();
		const shared = await client.listSharedProjects();

		assert.deepStrictEqual({
			mine: index.projects.map(p => p.projectId),
			writable: index.writable,
			shared: shared.projects.map(p => p.projectId),
			paths: requests.map(request => new URL(request).pathname.replace(/^.*\/v1/, '')),
		}, {
			mine: ['mine-1'],
			writable: false,
			shared: ['shared-1'],
			paths: ['/projects', '/multiplayer/projects'],
		});
	});

	test('sends writes with a command identifier and the expected method, path and body', async () => {
		const sent: { method: string | undefined; path: string; body: unknown; ifMatch: string | null }[] = [];
		const fetcher: CloudProjectsFetch = async (input, init) => {
			sent.push({
				method: init?.method,
				path: new URL(String(input)).pathname.replace(/^.*\/v1/, ''),
				body: init?.body === undefined ? undefined : JSON.parse(String(init.body)),
				ifMatch: new Headers(init?.headers).get('If-Match'),
			});
			return json(project('new'));
		};
		const client = new CloudProjectsManagementClient(new CloudProjectsApiClient(async () => 'token', fetcher), new CloudProjectsMockDataClient());

		await client.createProject({ commandId: 'c1', name: 'New', mode: 'selected', repositoryIds: ['1'], autonomy: CloudProjectAutonomy.L3 });
		await client.renameProject('p/1', 'Renamed', 'c2');
		await client.setAppearance('p1', { icon: 'Bug', color: '#ffffff' }, 'c3');
		await client.setAppearance('p1', { icon: null, color: 'violet' }, 'c8');
		await client.removeRepository('p1', '2', 'v2', 'c4');
		await client.removeRepository('p1', '3', '"v3"', 'c6');
		await client.removeRepository('p1', '4', '', 'c7');
		await client.deleteProject('p1', 'c5');

		assert.deepStrictEqual(sent, [
			{ method: 'POST', path: '/projects', body: { commandId: 'c1', name: 'New', mode: 'selected', repositoryIds: ['1'], autonomy: 'L3' }, ifMatch: null },
			{ method: 'PATCH', path: '/projects/p%2F1', body: { commandId: 'c2', name: 'Renamed' }, ifMatch: null },
			{ method: 'PUT', path: '/projects/p1/appearance', body: { commandId: 'c3', icon: 'Bug', color: '#ffffff' }, ifMatch: null },
			{ method: 'PUT', path: '/projects/p1/appearance', body: { commandId: 'c8', icon: null, color: 'violet' }, ifMatch: null },
			{ method: 'DELETE', path: '/projects/p1/repositories/2', body: { commandId: 'c4' }, ifMatch: '"v2"' },
			{ method: 'DELETE', path: '/projects/p1/repositories/3', body: { commandId: 'c6' }, ifMatch: '"v3"' },
			{ method: 'DELETE', path: '/projects/p1/repositories/4', body: { commandId: 'c7' }, ifMatch: null },
			{ method: 'DELETE', path: '/projects/p1', body: undefined, ifMatch: null },
		]);
	});

	test('reads the repository list version from the ETag header', async () => {
		const client = new CloudProjectsManagementClient(new CloudProjectsApiClient(async () => 'token',
			async () => json({ repositories: [{ repositoryId: 1, fullName: 'octo/a' }] }, { status: 200, headers: { ETag: '"abc"' } })), new CloudProjectsMockDataClient());

		assert.deepStrictEqual(await client.listRepositories('p1'), { repositories: [{ repositoryId: '1', fullName: 'octo/a' }], etag: '"abc"' });
	});

	test('maps icons and rejects colors that are neither named nor plain hex', () => {
		const blue = 'var(--vscode-cloudProjects-iconBlue)';
		assert.deepStrictEqual({
			known: cloudProjectIcon('Bug').id,
			fallback: cloudProjectFallbackIcon.id,
			fallbacks: [undefined, '', 'bug', 'NotAnIcon', 'constructor', '__proto__'].map(icon => cloudProjectIcon(icon) === cloudProjectFallbackIcon),
			named: ['neutral', 'green', 'blue', 'violet', 'pink', 'red', 'orange', 'yellow'].map(color => sanitizeCloudProjectColor(color)),
			hex: ['#aabbcc', '#ABC'].map(color => sanitizeCloudProjectColor(color)),
			rejected: [undefined, '', 'Blue', 'purple', 'constructor', '#aabbccd', '#abc\n', 'var(--x)', 'red; background: url(x)', '#fff; background: url(x)'].map(color => sanitizeCloudProjectColor(color)),
		}, {
			known: 'Bug',
			fallback: 'Layers',
			fallbacks: [true, true, true, true, true, true],
			named: ['Gray', 'Green', 'Blue', 'Purple', 'Pink', 'Red', 'Orange', 'Yellow'].map(name => `var(--vscode-cloudProjects-icon${name})`),
			hex: ['#aabbcc', '#ABC'],
			rejected: [blue, blue, blue, blue, blue, blue, blue, blue, blue, blue],
		});
	});

	test('derives the condition of a project and whether a repository can be removed', () => {
		const ready = { ...project('a'), coordinator: { sessionId: 's' } } as never;
		const stopped = { ...project('b'), status: 'stopped', coordinator: { sessionId: 's' } } as never;
		const pending = { ...project('c'), coordinator: null } as never;
		const single = { ...project('d'), repositories: { mode: 'selected', repositories: [{ repositoryId: '1', fullName: 'octo/a' }] } } as never;

		assert.deepStrictEqual({
			ready: getCloudProjectCondition(ready),
			stopped: getCloudProjectCondition(stopped),
			pending: getCloudProjectCondition(pending),
			removeFromTwo: canRemoveCloudProjectRepository(ready),
			removeLast: canRemoveCloudProjectRepository(single),
		}, {
			ready: CloudProjectCondition.Ready,
			stopped: CloudProjectCondition.Stopped,
			pending: CloudProjectCondition.CoordinatorPending,
			removeFromTwo: true,
			removeLast: false,
		});
	});
});

suite('Cloud Projects model', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	function createModel(management: CloudProjectsMockManagement): CloudProjectsModel {
		return store.add(new CloudProjectsModel(() => management));
	}

	test('a background refresh does not overlap a read that is still running', async () => {
		const management = new CloudProjectsMockManagement();
		let reads = 0;
		let release!: () => void;
		const gate = new Promise<void>(resolve => { release = resolve; });
		management.listProjects = async () => { reads++; await gate; return { projects: [], writable: true }; };
		const model = createModel(management);
		const first = model.refresh();
		await model.refresh({ background: true });
		release();
		await first;
		await model.refresh({ background: true });
		assert.strictEqual(reads, 2);
	});

	test('a coordinator is gone only after a successful read stops listing it', async () => {
		const management = new CloudProjectsMockManagement();
		const model = createModel(management);
		await model.refresh();
		const project = model.state.kind === 'ready' ? model.state.projects.find(p => p.coordinator?.sessionId) : undefined;
		const sessionId = project!.coordinator!.sessionId!;
		const results = [model.isCoordinatorGone(sessionId), model.isCoordinatorGone('never-listed')];
		const list = management.listProjects.bind(management);
		management.listProjects = async () => { throw new Error('boom'); };
		await model.refresh();
		results.push(model.isCoordinatorGone(sessionId));
		management.listProjects = async () => ({ ...(await list()), projects: [] });
		await model.refresh();
		results.push(model.isCoordinatorGone(sessionId), model.isCoordinatorGone('never-listed'));
		assert.deepStrictEqual(results, [false, false, false, true, false]);
	});

	test('a refresh that needs a fresh answer waits for the running read and then reads again', async () => {
		const management = new CloudProjectsMockManagement();
		let reads = 0;
		let release!: () => void;
		const gate = new Promise<void>(resolve => { release = resolve; });
		management.listProjects = async () => { reads++; if (reads === 1) { await gate; } return { projects: [], writable: true }; };
		const model = createModel(management);
		const first = model.refresh({ background: true });
		const fresh = model.refresh({ background: true, afterCurrent: true });
		release();
		await Promise.all([first, fresh]);
		assert.strictEqual(reads, 2);
	});

	test('a replaced coordinator is not a deleted project', async () => {
		const management = new CloudProjectsMockManagement();
		const model = createModel(management);
		await model.refresh();
		const original = model.state.kind === 'ready' ? model.state.projects.find(p => p.coordinator?.sessionId) : undefined;
		const list = management.listProjects.bind(management);
		management.listProjects = async () => {
			const index = await list();
			return { ...index, projects: index.projects.map(p => p.projectId === original!.projectId ? { ...p, coordinator: { sessionId: 'replacement' } } : p) };
		};
		await model.refresh();
		assert.deepStrictEqual([model.isCoordinatorGone(original!.coordinator!.sessionId!), model.isCoordinatorGone('replacement')], [false, false]);
	});

	test('a background refresh that fails for a passing reason keeps the list, but sign-out still shows', async () => {
		const management = new CloudProjectsMockManagement();
		const model = createModel(management);
		await model.refresh();
		const list = management.listProjects.bind(management);
		const kinds: string[] = [];
		for (const failure of [new Error('boom'), new CloudProjectsApiError('x', 'not_authorized', 403, false)]) {
			management.listProjects = async () => { throw failure; };
			await model.refresh({ background: true });
			kinds.push(model.state.kind);
			management.listProjects = list;
			await model.refresh();
		}
		management.listProjects = async () => { throw new Error('boom'); };
		await model.refresh();
		kinds.push(model.state.kind);
		assert.deepStrictEqual(kinds, ['ready', 'notAuthorized', 'error']);
	});

	test('reports signed-out and not-authorized states, and recovers on refresh', async () => {
		const failing = new CloudProjectsMockManagement();
		let failure: Error | undefined = new CloudProjectsApiError('x', 'not_signed_in', undefined, false);
		failing.listProjects = async () => { if (failure) { throw failure; } return { projects: [], writable: true }; };
		const model = createModel(failing);

		const states: string[] = [];
		await model.refresh();
		states.push(model.state.kind);
		failure = new CloudProjectsApiError('x', 'not_authorized', 403, false);
		await model.refresh();
		states.push(model.state.kind);
		failure = new Error('boom');
		await model.refresh();
		states.push(model.state.kind);
		failure = undefined;
		await model.refresh();
		states.push(model.state.kind);

		assert.deepStrictEqual(states, ['signedOut', 'notAuthorized', 'error', 'ready']);
	});

	test('keeps projects usable when shared projects fail, and ignores a stale refresh', async () => {
		const management = new CloudProjectsMockManagement();
		management.listSharedProjects = async () => { throw new Error('unavailable'); };
		const model = createModel(management);
		await model.refresh();
		const state = model.state;
		assert.deepStrictEqual(state.kind === 'ready' ? { shared: state.shared.length, sharedUnavailable: state.sharedUnavailable, writable: state.writable } : state, { shared: 0, sharedUnavailable: true, writable: true });

		let releaseFirst!: () => void;
		const slow = new CloudProjectsMockManagement();
		const original = slow.listProjects.bind(slow);
		let calls = 0;
		slow.listProjects = async () => {
			if (calls++ === 0) {
				await new Promise<void>(resolve => releaseFirst = resolve);
				return { projects: [], writable: false };
			}
			return original();
		};
		const staleModel = createModel(slow);
		const first = staleModel.refresh();
		await staleModel.refresh();
		releaseFirst();
		await first;

		assert.strictEqual(staleModel.state.kind === 'ready' ? staleModel.state.projects.length : -1, 1);
	});

	test('reads each project part on its own', async () => {
		const management = new CloudProjectsMockManagement();
		const model = createModel(management);
		await model.refresh();
		const mine = model.state.kind === 'ready' ? model.state.projects[0] : undefined;
		assert.ok(mine);

		const details = await model.getDetails(mine);
		management.getOpenInboxCount = async () => { throw new Error('inbox'); };
		const partial = await model.getDetails(mine);

		assert.deepStrictEqual({ workers: details.workers.length, inbox: details.inboxCount, partialWorkers: partial.workers.length, partialInbox: partial.inboxCount }, { workers: 2, inbox: 2, partialWorkers: 2, partialInbox: undefined });
	});
});

suite('Cloud Projects write runner', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	function createUi(retry: boolean) {
		const errors: string[] = [];
		const ui: ICloudProjectsWriteUi = {
			confirmRetryAfterUnknownOutcome: async () => retry,
			showError: message => errors.push(message),
		};
		return { ui, errors };
	}

	test('retries an unknown outcome with the same command identifier', async () => {
		const { ui } = createUi(true);
		const commandIds: string[] = [];

		const result = await runCloudProjectsWrite(ui, 'Renaming', async commandId => {
			commandIds.push(commandId);
			if (commandIds.length === 1) {
				throw new CloudProjectsApiError('lost', 'unknown_outcome', undefined, true);
			}
			return 'done';
		});

		assert.deepStrictEqual({ status: result.status, same: commandIds.length === 2 && commandIds[0] === commandIds[1] }, { status: CloudProjectsWriteStatus.Succeeded, same: true });
	});

	test('does not send again when the user declines, or after a known failure', async () => {
		const declined = createUi(false);
		let declinedCalls = 0;
		const unknown = await runCloudProjectsWrite(declined.ui, 'Renaming', async () => { declinedCalls++; throw new CloudProjectsApiError('lost', 'unknown_outcome', undefined, true); });

		const conflict = createUi(true);
		let conflictCalls = 0;
		const precondition = await runCloudProjectsWrite(conflict.ui, 'Removing', async () => { conflictCalls++; throw new CloudProjectsApiError('changed', 'precondition_failed', 412, false); });

		const gone = createUi(true);
		const missing = await runCloudProjectsWrite(gone.ui, 'Renaming', async () => { throw new CloudProjectsApiError('no', 'http_404', 404, false); });

		assert.deepStrictEqual({
			unknown: [unknown.status, declinedCalls],
			precondition: [precondition.status, conflictCalls, conflict.errors.length],
			missing: [missing.status, gone.errors.length],
		}, {
			unknown: [CloudProjectsWriteStatus.Unknown, 1],
			precondition: [CloudProjectsWriteStatus.Conflict, 1, 1],
			missing: [CloudProjectsWriteStatus.Gone, 1],
		});
	});
});

suite('Cloud Projects coordinator info', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	test('reports hold and stopped state of the project owning a coordinator session', async () => {
		const management = new CloudProjectsMockManagement();
		management.listProjects = async () => ({
			writable: true,
			projects: [
				{ ...project('held'), coordinator: { sessionId: 'coordinator-held', hold: { resetAt: 'later' } } },
				{ ...project('stopped'), status: 'stopped', coordinator: { sessionId: 'coordinator-stopped' } },
			] as never,
		});
		const model = store.add(new CloudProjectsModel(() => management));
		await model.refresh();

		assert.deepStrictEqual({
			held: model.getCoordinatorInfo('coordinator-held'),
			stopped: model.getCoordinatorInfo('coordinator-stopped'),
			unknown: model.getCoordinatorInfo('other'),
		}, {
			held: { hold: { resetAt: 'later' }, projectName: 'held', projectStopped: false },
			stopped: { hold: undefined, projectName: 'stopped', projectStopped: true },
			unknown: undefined,
		});
	});
});

suite('Cloud Projects pins and recent projects', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	const project = (projectId: string) => ({ projectId } as ICloudProject);

	test('pinned projects come first in the order they were pinned and unknown stored values are ignored', () => {
		const projects = ['a', 'b', 'c', 'd'].map(project);
		assert.deepStrictEqual({
			sorted: sortPinnedCloudProjectsFirst(projects, ['c', 'gone', 'a']).map(p => p.projectId),
			toggled: [togglePinnedCloudProject(['a'], 'b'), togglePinnedCloudProject(['a', 'b'], 'a')],
			parsed: [parseCloudProjectIdList('["a",1,"a","b"]'), parseCloudProjectIdList('nonsense'), parseCloudProjectIdList(undefined)],
		}, {
			sorted: ['c', 'a', 'b', 'd'],
			toggled: [['a', 'b'], ['b']],
			parsed: [['a', 'b'], [], []],
		});
	});

	test('the last ten opened projects are kept, newest first and without repeats', () => {
		let recent: readonly string[] = [];
		for (let i = 0; i < 12; i++) {
			recent = recordOpenedCloudProject(recent, `p${i}`);
		}
		recent = recordOpenedCloudProject(recent, 'p5');
		assert.deepStrictEqual({
			recent,
			listed: getRecentCloudProjects(['p5', 'p11'].map(project), recent).map(p => p.projectId),
		}, {
			recent: ['p5', 'p11', 'p10', 'p9', 'p8', 'p7', 'p6', 'p4', 'p3', 'p2'],
			listed: ['p5', 'p11'],
		});
	});
});

suite('Cloud Projects list details', () => {

	ensureNoDisposablesAreLeakedInTestSuite();

	test('a search route that refuses the token falls back to the own repositories and follows empty pages', async () => {
		const urls: string[] = [];
		const fetchFn: CloudProjectsFetch = async input => {
			const url = String(input);
			urls.push(url);
			if (url.includes('repositories/search')) {
				return json({ error: { code: 'person_token_required', message: 'x' } }, { status: 403 });
			}
			const body = url.includes('cursor=c1') ? { items: [{ id: 2, fullName: 'octo/Aster-cli' }, { id: '3', fullName: 'octo/other' }] } : { items: [], nextCursor: 'c1' };
			return json(body);
		};
		const management = new CloudProjectsManagementClient(new CloudProjectsApiClient(async () => 'token', fetchFn), new CloudProjectsMockDataClient());
		const found = await management.searchRepositories('aster');
		const second = await management.searchRepositories('aster', 2);
		assert.deepStrictEqual({ found, second, calls: urls.length }, { found: [{ repositoryId: '2', fullName: 'octo/Aster-cli' }], second: [], calls: 4 });
	});

	test('a shared project has a link only when the service gave an https one', () => {
		const link = (value: unknown) => parseCloudProjectsSharedProject({ id: 'p', name: 'n', link: value })?.link;
		assert.deepStrictEqual([link('https://example.com/p'), link('javascript:alert(1)'), link('http://example.com'), link(undefined), link('not a url')], ['https://example.com/p', undefined, undefined, undefined, undefined]);
	});

	test('new projects start at Suggest, and the project that runs the others cannot be deleted', () => {
		assert.deepStrictEqual({
			defaultAutonomy: getCloudProjectDefaultAutonomy(),
			ordinary: getCloudProjectActionAvailability(true, false).delete,
			orchestrator: getCloudProjectActionAvailability(true, false, true).delete,
		}, { defaultAutonomy: CloudProjectAutonomy.L1, ordinary: true, orchestrator: false });
	});
});

suite('Cloud Projects repository search, creation and shared projects', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	const pathOf = (input: RequestInfo | URL) => new URL(String(input)).pathname.replace(/^.*\/v1/, '') + new URL(String(input)).search;

	test('reads search results by their id, puts the exact match first and pages only by nextPage', () => {
		const page = parseCloudProjectRepositorySearchPage({
			exactMatch: { id: 7, fullName: 'octo/exact', defaultBranch: 'main', private: false, ownerIsOrg: true },
			preferredItems: [{ id: 8, fullName: 'octo/preferred' }],
			items: [{ id: 8, fullName: 'octo/preferred' }, { id: 9, fullName: 'octo/other' }, { fullName: 'no-id' }],
			nextPage: 2,
			incomplete: true,
			windowLimited: false,
		});
		const many = parseCloudProjectRepositorySearchPage({ items: Array.from({ length: 30 }, (_, index) => ({ id: index + 1, fullName: `octo/r${index}` })) });
		const beyond = parseCloudProjectRepositorySearchPage({ items: [], nextPage: 51, windowLimited: true });
		assert.deepStrictEqual({
			names: page?.repositories.map(repository => `${repository.repositoryId}:${repository.fullName}`),
			nextPage: page?.nextPage, incomplete: page?.incomplete, windowLimited: page?.windowLimited,
			fullPageHasNext: many?.nextPage, beyond,
			notASearchAnswer: parseCloudProjectRepositorySearchPage({ nothing: true }),
		}, {
			names: ['7:octo/exact', '8:octo/preferred', '9:octo/other'],
			nextPage: 2, incomplete: true, windowLimited: false,
			fullPageHasNext: undefined,
			beyond: { repositories: [], nextPage: undefined, incomplete: false, windowLimited: true },
			notASearchAnswer: undefined,
		});
	});

	test('a search asks for a page between 1 and 50 and never sends a text over 256 bytes', async () => {
		const urls: string[] = [];
		const fetcher: CloudProjectsFetch = async input => { urls.push(pathOf(input)); return json({ items: [{ id: 1, fullName: 'octo/a' }], nextPage: 3 }); };
		const client = new CloudProjectsManagementClient(new CloudProjectsApiClient(async () => 'token', fetcher), new CloudProjectsMockDataClient());
		const first = await client.searchRepositoryPage('https://github.com/octo/a', 99);
		const tooLong = await client.searchRepositoryPage('é'.repeat(129)).catch(error => error instanceof CloudProjectsApiError ? error.code : 'other');
		assert.deepStrictEqual({ urls, next: first.nextPage, tooLong }, { urls: ['/repositories/search?q=https%3A%2F%2Fgithub.com%2Focto%2Fa&page=50'], next: 3, tooLong: 'invalid_repository_search' });
	});

	test('creating a project gives up one attempt after its own limit, and other writes have none', async () => {
		const signals: boolean[] = [];
		const fetcher: CloudProjectsFetch = async (_input, init) => {
			signals.push(!!init?.signal);
			return json({ projectId: 'p', name: 'n', createdAt: '2025-01-01T00:00:00Z', updatedAt: '2025-01-01T00:00:00Z', repositories: { mode: 'selected', repositories: [] } });
		};
		const client = new CloudProjectsManagementClient(new CloudProjectsApiClient(async () => 'token', fetcher), new CloudProjectsMockDataClient());
		await client.createProject({ commandId: 'c1', name: 'n', mode: 'selected', repositoryIds: [] });
		await client.renameProject('p', 'm', 'c2');

		const hung: CloudProjectsFetch = (_input, init) => new Promise((_resolve, reject) => init?.signal?.addEventListener('abort', () => reject(new DOMException('aborted', 'AbortError'))));
		const api = new CloudProjectsApiClient(async () => 'token', hung);
		const error = await api.write('projects', { commandId: 'c3' }, { timeoutMs: 5, retries: 0 }).catch(reason => reason);
		assert.deepStrictEqual({ signals, hung: error instanceof CloudProjectsApiError ? [error.code, error.outcomeUnknown] : 'other' }, { signals: [true, false], hung: ['unknown_outcome', true] });
	});

	test('a refused creation is described in plain words', () => {
		const refuse = (status: number, code: string) => describeCloudProjectCreateError(new CloudProjectsApiError('server text', code, status, false));
		const described = Object.fromEntries([
			[409, 'project_exists'], [409, 'command_conflict'], [409, 'project_deleted'], [409, 'kit_already_applied'], [409, 'projects_disabled'],
			[422, 'project_limit'], [422, 'project_repository_not_connected'], [409, 'project_repository_not_connected'], [429, 'github_quota_reserved'],
		].map(([status, code]) => [`${status} ${code}`, !!refuse(status as number, code as string)]));
		assert.deepStrictEqual({ described, unknown: refuse(400, 'something_else'), notAnApiError: describeCloudProjectCreateError(new Error('x')) }, {
			described: Object.fromEntries(Object.keys(described).map(key => [key, true])),
			unknown: undefined,
			notAnApiError: undefined,
		});
		assert.notStrictEqual(refuse(422, 'project_repository_not_connected'), refuse(409, 'project_repository_not_connected'));
	});

	test('the chosen autonomy is written after the service reads its own value from the nested settings, with the version it gave', async () => {
		const writes: { path: string; ifMatch: string | null; body: unknown }[] = [];
		let settings: unknown;
		const fetcher: CloudProjectsFetch = async (input, init) => {
			if (init?.method === 'PUT') {
				writes.push({ path: pathOf(input), ifMatch: new Headers(init.headers).get('If-Match'), body: JSON.parse(String(init.body)) });
				return json({});
			}
			return json(settings);
		};
		const client = new CloudProjectsManagementClient(new CloudProjectsApiClient(async () => 'token', fetcher), new CloudProjectsMockDataClient());
		settings = { project: { autonomy: 'l3', effective: { autonomy: 'l3' }, etag: 'v1' } };
		await client.ensureProjectAutonomy('p', 'l3', 'c1');
		settings = { project: { effective: { autonomy: 'l1' } } };
		await client.ensureProjectAutonomy('p', 'l3', 'c2');
		settings = { project: { autonomy: 'l1', effective: { autonomy: 'l1' }, etag: 'v2' } };
		await client.ensureProjectAutonomy('p', 'l3', 'c3');
		assert.deepStrictEqual(writes, [
			{ path: '/projects/p/settings', ifMatch: null, body: { commandId: 'c2', autonomy: 'l3' } },
			{ path: '/projects/p/settings', ifMatch: '"v2"', body: { commandId: 'c3', autonomy: 'l3' } },
		]);
	});

	test('a cut-short list of shared projects is reported, and an answer without the flag is complete', async () => {
		const answer = (extra: Record<string, unknown>): CloudProjectsFetch => async () => json({ projects: [{ id: 's', name: 'S', owner: { id: 1, login: 'ann' }, repositories: [], createdAt: '2025-01-01T00:00:00Z' }], ...extra });
		const read = async (extra: Record<string, unknown>) => (await new CloudProjectsManagementClient(new CloudProjectsApiClient(async () => 'token', answer(extra)), new CloudProjectsMockDataClient()).listSharedProjects()).truncated;
		assert.deepStrictEqual({ cut: await read({ truncated: true }), whole: await read({}) }, { cut: true, whole: false });

		const management = new CloudProjectsMockManagement();
		management.listSharedProjects = async () => ({ projects: [], truncated: true });
		const model = store.add(new CloudProjectsModel(() => management));
		await model.refresh();
		assert.strictEqual(model.state.kind === 'ready' ? model.state.sharedTruncated : undefined, true);
	});

	test('a shared conversation reads its metadata every 10 seconds while its events are read each time, and a send reads it again', async () => {
		let now = 0;
		const client = new CloudProjectsMockSharedClient();
		let metadataReads = 0;
		const getChat = client.getChat.bind(client);
		client.getChat = async () => { metadataReads++; return getChat(); };
		const backend = new CloudProjectsSharedChatBackend(client, () => now);
		const counts: number[] = [];
		for (const time of [0, 3000, 6000, 9000, 10000, 13000]) {
			now = time;
			await backend.getSnapshot('p');
			counts.push(metadataReads);
		}
		await backend.sendCommand('p', { commandId: 'c', kind: 'send' as never, payload: { text: 'hi' } });
		await backend.getSnapshot('p');
		counts.push(metadataReads);
		assert.deepStrictEqual(counts, [1, 1, 1, 1, 2, 2, 3]);
	});
});
