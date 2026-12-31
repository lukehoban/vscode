/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { URI } from '../../../../../../../base/common/uri.js';
import { ICloudProject } from '../../common/cloudProjects.js';
import { ICloudProjectSessionSummary } from '../../common/cloudProjectsDataModels.js';
import { CloudProjectsViewState } from '../../common/cloudProjectsModel.js';
import { createCloudProjectsLink, ICloudProjectsLinkContext, parseCloudProjectsLink, resolveCloudProjectsLink } from '../../common/cloudProjectsLinks.js';

function project(projectId: string, extra: Partial<ICloudProject> = {}): ICloudProject {
	return { projectId, name: projectId, createdAt: '2025-01-01T00:00:00.000Z', updatedAt: '2025-01-01T00:00:00.000Z', repositories: { mode: 'selected', repositories: [] }, coordinator: { sessionId: `${projectId}-coordinator` }, ...extra };
}

function parse(url: string) {
	return parseCloudProjectsLink(URI.parse(url), 'sample');
}

function context(states: CloudProjectsViewState[], workers: Record<string, ICloudProjectSessionSummary[] | 'fail' | 'partial'> = {}, enabled = true): { context: ICloudProjectsLinkContext; refreshes: () => number } {
	let index = 0;
	let refreshes = 0;
	return {
		refreshes: () => refreshes,
		context: {
			enabled,
			model: {
				get state() { return states[Math.min(index, states.length - 1)]; },
				async refresh() { refreshes++; index++; },
			},
			async listWorkers(scope) {
				const list = workers[scope.projectId] ?? [];
				if (list === 'fail') {
					throw new Error('failed');
				}
				return list === 'partial' ? { workers: [], complete: false } : { workers: list, complete: true };
			},
		},
	};
}

function ready(projects: ICloudProject[], shared: ICloudProject[] = [], sharedUnavailable = false): CloudProjectsViewState {
	return { kind: 'ready', projects, shared, sharedUnavailable, writable: true };
}

suite('Cloud Projects links', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('parses the accepted shapes and ignores unknown panes', () => {
		assert.deepStrictEqual([
			parse('sample://cloud-projects'),
			parse('sample://cloud-projects/'),
			parse('sample://cloud-projects/projects/p1'),
			parse('sample://cloud-projects/projects/p1?tab=library'),
			parse('sample://cloud-projects/projects/p1?tab=nonsense'),
			parse('sample://cloud-projects/projects/p1/sessions/s1'),
			parse('sample://cloud-projects/sessions/s1'),
			parse('sample://other/projects/p1'),
		], [
			{ kind: 'list' },
			{ kind: 'list' },
			{ kind: 'project', projectId: 'p1', tab: undefined },
			{ kind: 'project', projectId: 'p1', tab: 'library' },
			{ kind: 'project', projectId: 'p1', tab: undefined },
			{ kind: 'session', projectId: 'p1', sessionId: 's1' },
			{ kind: 'session', sessionId: 's1' },
			undefined,
		]);
	});

	test('rejects malformed links', () => {
		const long = 'a'.repeat(129);
		assert.deepStrictEqual([
			'sample://cloud-projects/projects',
			'sample://cloud-projects/projects/p1/extra',
			'sample://cloud-projects/projects//sessions/s1',
			'sample://cloud-projects/projects/p1?tab=inbox&tab=library',
			'sample://cloud-projects/projects/%2e%2e',
			'sample://cloud-projects/projects/.hidden',
			`sample://cloud-projects/sessions/${long}`,
			'sample://cloud-projects/sessions/a/b',
			'sample://cloud-projects/unknown',
			'other://cloud-projects/projects/p1',
		].map(url => parse(url)), Array(10).fill('invalid'));
	});

	test('creates the link of a project', () => {
		assert.deepStrictEqual([createCloudProjectsLink('sample', 'p1'), createCloudProjectsLink('sample', 'p1', 'inbox')], ['sample://cloud-projects/projects/p1', 'sample://cloud-projects/projects/p1?tab=inbox']);
	});

	test('opens nothing while Cloud Projects is off', async () => {
		const { context: ctx, refreshes } = context([ready([project('p1')])], {}, false);
		assert.deepStrictEqual([await resolveCloudProjectsLink({ kind: 'project', projectId: 'p1' }, ctx), refreshes()], [{ kind: 'disabled' }, 0]);
	});

	test('opens the overview of a project that has no pane, and the named pane otherwise', async () => {
		const p1 = project('p1');
		const { context: ctx } = context([ready([p1])]);
		const outcomes = [await resolveCloudProjectsLink({ kind: 'project', projectId: 'p1' }, ctx), await resolveCloudProjectsLink({ kind: 'project', projectId: 'p1', tab: 'inbox' }, ctx)];
		assert.deepStrictEqual(outcomes, [{ kind: 'project', project: p1, shared: false, tab: 'overview' }, { kind: 'project', project: p1, shared: false, tab: 'inbox' }]);
	});

	test('waits for the list to load, and reloads once before saying a project is not found', async () => {
		const p1 = project('p1');
		const loading = context([{ kind: 'loading' }, ready([p1])]);
		const found = await resolveCloudProjectsLink({ kind: 'project', projectId: 'p1' }, loading.context);
		const missing = context([ready([]), ready([p1])]);
		const reloaded = await resolveCloudProjectsLink({ kind: 'project', projectId: 'p1' }, missing.context);
		const absent = context([ready([])]);
		const notFound = await resolveCloudProjectsLink({ kind: 'project', projectId: 'p1' }, absent.context);
		assert.deepStrictEqual([found.kind, loading.refreshes(), reloaded.kind, missing.refreshes(), notFound, absent.refreshes()], ['project', 1, 'project', 1, { kind: 'notFound' }, 1]);
	});

	test('says the list could not be loaded instead of not found', async () => {
		const outcomes = [];
		for (const state of [{ kind: 'error', message: 'x' }, { kind: 'signedOut' }, { kind: 'reauthorize' }, { kind: 'notAuthorized' }] as CloudProjectsViewState[]) {
			outcomes.push(await resolveCloudProjectsLink({ kind: 'project', projectId: 'p1' }, context([state]).context));
		}
		const sharedMissing = await resolveCloudProjectsLink({ kind: 'project', projectId: 'p1' }, context([ready([], [], true)]).context);
		assert.deepStrictEqual([...outcomes, sharedMissing], [
			{ kind: 'unavailable', reason: 'failed' },
			{ kind: 'unavailable', reason: 'signedOut' },
			{ kind: 'unavailable', reason: 'reauthorize' },
			{ kind: 'unavailable', reason: 'notAuthorized' },
			{ kind: 'unavailable', reason: 'failed' },
		]);
	});

	test('opens the shared view for a shared project and hides orchestrator projects', async () => {
		const shared = project('s1');
		const hidden = project('o1', { orchestrator: true });
		const { context: ctx } = context([ready([hidden], [shared])]);
		const sharedOutcome = await resolveCloudProjectsLink({ kind: 'project', projectId: 's1', tab: 'library' }, ctx);
		const hiddenOutcome = await resolveCloudProjectsLink({ kind: 'project', projectId: 'o1' }, ctx);
		assert.deepStrictEqual([sharedOutcome, hiddenOutcome], [{ kind: 'project', project: shared, shared: true, tab: 'overview' }, { kind: 'notFound' }]);
	});

	test('finds a session through the workers of its project', async () => {
		const p1 = project('p1');
		const p2 = project('p2');
		const { context: ctx } = context([ready([p1, p2])], { p1: [], p2: [{ sessionId: 's1', title: 'Worker' }] });
		const byId = await resolveCloudProjectsLink({ kind: 'session', sessionId: 's1' }, ctx);
		const inProject = await resolveCloudProjectsLink({ kind: 'session', sessionId: 's1', projectId: 'p2' }, ctx);
		const wrongProject = await resolveCloudProjectsLink({ kind: 'session', sessionId: 's1', projectId: 'p1' }, ctx);
		assert.deepStrictEqual([byId, inProject, wrongProject], [
			{ kind: 'session', project: p2, sessionId: 's1', title: 'Worker' },
			{ kind: 'session', project: p2, sessionId: 's1', title: 'Worker' },
			{ kind: 'notFound' },
		]);
	});

	test('does not call a session missing when a worker list failed or was cut short', async () => {
		const p1 = project('p1');
		const failed = await resolveCloudProjectsLink({ kind: 'session', sessionId: 's1' }, context([ready([p1])], { p1: 'fail' }).context);
		const partial = await resolveCloudProjectsLink({ kind: 'session', sessionId: 's1' }, context([ready([p1])], { p1: 'partial' }).context);
		assert.deepStrictEqual([failed, partial], [{ kind: 'unavailable', reason: 'failed' }, { kind: 'unavailable', reason: 'failed' }]);
	});

	test('rejects an invalid link and opens the list without reading', async () => {
		const { context: ctx, refreshes } = context([ready([])]);
		assert.deepStrictEqual([await resolveCloudProjectsLink('invalid', ctx), await resolveCloudProjectsLink({ kind: 'list' }, ctx), refreshes()], [{ kind: 'invalid' }, { kind: 'list' }, 0]);
	});
});
