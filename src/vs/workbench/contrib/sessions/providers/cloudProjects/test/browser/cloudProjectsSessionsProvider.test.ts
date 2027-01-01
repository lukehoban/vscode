/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { timeout } from '../../../../../../../base/common/async.js';
import { DisposableStore } from '../../../../../../../base/common/lifecycle.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { ICloudProject } from '../../common/cloudProjects.js';
import { ICloudProjectsManagement } from '../../common/cloudProjectsManagement.js';
import { CloudProjectsModel } from '../../common/cloudProjectsModel.js';
import { getCloudProjectsCoordinatorResource } from '../../common/cloudProjectsChat.js';
import { CloudProjectsSessionsProvider } from '../../browser/cloudProjectsSessionsProvider.js';

suite('Cloud Projects sessions provider', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('publishes readable coordinator sessions and hides orchestrator projects', async () => {
		const store = new DisposableStore();
		try {
			const project: ICloudProject = {
				projectId: 'project-1',
				name: 'Aster editor',
				createdAt: '2025-01-01T00:00:00.000Z',
				updatedAt: '2025-01-02T00:00:00.000Z',
				repositories: { mode: 'selected', repositories: [] },
				coordinator: { sessionId: 'coordinator-1' },
			};
			let projects: readonly ICloudProject[] = [project, { ...project, projectId: 'orchestrator', orchestrator: true }];
			const management = { listProjects: async () => ({ projects, writable: true }), listSharedProjects: async () => ({ projects: [], truncated: false }), getGrantState: async () => 'granted' } as unknown as ICloudProjectsManagement;
			const model = store.add(new CloudProjectsModel(() => management));
			const provider = store.add(new CloudProjectsSessionsProvider(model));
			const changes: number[] = [];
			store.add(provider.onDidChangeSessions(event => changes.push(event.added.length + event.changed.length + event.removed.length)));

			await model.refresh();

			const [session] = provider.getSessions();
			assert.ok(session);
			assert.strictEqual(session.title.get(), 'Aster editor');
			assert.strictEqual(provider.getSession(getCloudProjectsCoordinatorResource('coordinator-1')), session);
			assert.strictEqual(provider.getSessions().some(candidate => candidate.resource.path.includes('orchestrator')), false);
			assert.strictEqual(changes[0], 1);
			// Named in the Sessions list and title bar without claiming a workspace.
			assert.deepStrictEqual({ groupLabel: session.groupLabel, workspace: session.workspace.get() }, { groupLabel: 'Cloud Projects', workspace: undefined });
			// Any other application id is hidden by the Sessions list's default filters.
			assert.strictEqual(session.application.get().id, 'vscode');
			// The new-chat composer asks every provider; it must get "no support", not an exception.
			assert.strictEqual(provider.getNestedChatWorkspaceSupport(session.sessionId, session.resource, undefined), undefined);

			assert.strictEqual(session.isRead.get(), true);
			await provider.setSessionReadState(session.sessionId, false);
			assert.strictEqual(session.isRead.get(), false);
			await provider.setSessionReadState(session.sessionId, true);
			assert.strictEqual(session.isRead.get(), true);

			projects = [{ ...project, name: 'Updated project', updatedAt: '2025-01-03T00:00:00.000Z' }];
			await model.refresh();
			assert.strictEqual(provider.getSession(session.resource)?.title.get(), 'Updated project');
			assert.deepStrictEqual(changes, [1, 1, 1, 1]);
		} finally {
			store.dispose();
		}
	});

	function setup(store: DisposableStore, read: () => Promise<{ projects: readonly ICloudProject[]; writable: boolean }>) {
		const management = { listProjects: read, listSharedProjects: async () => ({ projects: [], truncated: false }), getGrantState: async () => 'granted' } as unknown as ICloudProjectsManagement;
		const model = store.add(new CloudProjectsModel(() => management));
		const provider = store.add(new CloudProjectsSessionsProvider(model));
		return { model, provider };
	}

	test('shows when the coordinator was last active, not when the project was last changed', async () => {
		const store = new DisposableStore();
		try {
			const project = (id: string): ICloudProject => ({ projectId: id, name: id, createdAt: '2025-01-01T00:00:00.000Z', updatedAt: '2025-01-02T00:00:00.000Z', repositories: { mode: 'selected', repositories: [] }, coordinator: { sessionId: `c-${id}` } });
			let times = new Map([['c-active', '2025-01-05T00:00:00.000Z'], ['c-older', '2025-01-01T12:00:00.000Z']]);
			const management = {
				listProjects: async () => ({ projects: [project('active'), project('older'), project('unknown')], writable: true }),
				listSharedProjects: async () => ({ projects: [], truncated: false }), getGrantState: async () => 'granted',
				getCoordinatorActivity: async () => times,
			} as unknown as ICloudProjectsManagement;
			const model = store.add(new CloudProjectsModel(() => management));
			const provider = store.add(new CloudProjectsSessionsProvider(model));
			const read = () => provider.getSessions().map(session => session.updatedAt.get().toISOString().slice(0, 10));

			await model.refresh();
			await timeout(0);
			const first = read();
			// A later read that says nothing keeps what is known.
			times = new Map();
			await model.refresh();
			await timeout(0);
			assert.deepStrictEqual([first, read()], [['2025-01-05', '2025-01-02', '2025-01-02'], ['2025-01-05', '2025-01-02', '2025-01-02']]);
		} finally {
			store.dispose();
		}
	});

	test('keeps its sessions while loading or after a failed read and clears them when access is lost', async () => {
		const store = new DisposableStore();
		try {
			const project: ICloudProject = { projectId: 'p', name: 'P', createdAt: '2025-01-01T00:00:00.000Z', updatedAt: '2025-01-01T00:00:00.000Z', repositories: { mode: 'selected', repositories: [] }, coordinator: { sessionId: 'c' } };
			let outcome: 'ok' | 'fail' | 'forbidden' = 'ok';
			const { model, provider } = setup(store, async () => {
				if (outcome === 'fail') {
					throw new Error('network');
				}
				if (outcome === 'forbidden') {
					throw new CloudProjectsApiError('no', 'not_authorized', 403, false);
				}
				return { projects: [project], writable: true };
			});
			const counts: number[] = [];
			await model.refresh();
			counts.push(provider.getSessions().length);
			outcome = 'fail';
			await model.refresh({ showLoading: true });
			counts.push(provider.getSessions().length);
			outcome = 'forbidden';
			await model.refresh();
			counts.push(provider.getSessions().length);
			assert.deepStrictEqual({ counts, state: model.state.kind }, { counts: [1, 1, 0], state: 'notAuthorized' });
		} finally {
			store.dispose();
		}
	});

	test('does not publish shared projects as coordinator sessions', async () => {
		const store = new DisposableStore();
		try {
			const project: ICloudProject = { projectId: 'p', name: 'P', createdAt: '2025-01-01T00:00:00.000Z', updatedAt: '2025-01-01T00:00:00.000Z', repositories: { mode: 'selected', repositories: [] }, coordinator: { sessionId: 'c' } };
			const management = { listProjects: async () => ({ projects: [], writable: true }), listSharedProjects: async () => ({ projects: [project], truncated: false }), getGrantState: async () => 'granted' } as unknown as ICloudProjectsManagement;
			const model = store.add(new CloudProjectsModel(() => management));
			const provider = store.add(new CloudProjectsSessionsProvider(model));
			await model.refresh();
			const shared = model.state.kind === 'ready' ? model.state.shared.map(entry => entry.projectId) : undefined;
			assert.deepStrictEqual({ state: model.state.kind, shared, sessions: provider.getSessions().length }, { state: 'ready', shared: ['p'], sessions: 0 });
		} finally {
			store.dispose();
		}
	});

	test('shows the closest codicon of the project and follows a change of it', async () => {
		const store = new DisposableStore();
		try {
			let project: ICloudProject = { projectId: 'p', name: 'P', icon: 'Bug', createdAt: '2025-01-01T00:00:00.000Z', updatedAt: '2025-01-01T00:00:00.000Z', repositories: { mode: 'selected', repositories: [] }, coordinator: { sessionId: 'c' } };
			const { model, provider } = setup(store, async () => ({ projects: [project], writable: true }));
			await model.refresh();
			const [session] = provider.getSessions();
			const before = session.icon.id;
			project = { ...project, icon: 'Rocket' };
			await model.refresh();
			assert.deepStrictEqual({ before, after: session.icon.id }, { before: 'bug', after: 'rocket' });
		} finally {
			store.dispose();
		}
	});

	test('reports no models and offers Auto, so the Sessions model picker stays hidden beside the coordinator chat picker', () => {
		const store = new DisposableStore();
		try {
			const management = { listProjects: async () => ({ projects: [], writable: true }), listSharedProjects: async () => ({ projects: [], truncated: false }), getGrantState: async () => 'granted' } as unknown as ICloudProjectsManagement;
			const provider = store.add(new CloudProjectsSessionsProvider(store.add(new CloudProjectsModel(() => management))));
			provider.setModel();
			assert.deepStrictEqual(
				{ snapshot: provider.getModelsSnapshot(), options: provider.getModelPickerOptions() },
				{
					snapshot: { models: [], desiredModelResolution: { kind: 'notRequested' }, modelTarget: undefined },
					options: { showUnavailableFeatured: false, showManageModelsAction: false, showAutoModel: true },
				});
		} finally {
			store.dispose();
		}
	});
});
