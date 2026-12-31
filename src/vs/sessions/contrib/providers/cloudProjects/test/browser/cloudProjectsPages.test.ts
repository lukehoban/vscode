/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { observableValue } from '../../../../../../base/common/observable.js';
import { URI } from '../../../../../../base/common/uri.js';
import { mock } from '../../../../../../base/test/common/mock.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../base/test/common/utils.js';
import { EditorInput } from '../../../../../../workbench/common/editor/editorInput.js';
import { IChatWidgetService } from '../../../../../../workbench/contrib/chat/browser/chat.js';
import { ISessionsService } from '../../../../../../workbench/contrib/sessions/browser/sessionsService.js';
import { ISessionsManagementService } from '../../../../../../workbench/contrib/sessions/common/sessionsManagement.js';
import { ICloudProjectsService } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { getCloudProjectsCoordinatorResource } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsChat.js';
import { IEditorGroup, IEditorGroupsService, IEditorPart } from '../../../../../../workbench/services/editor/common/editorGroupsService.js';
import { IEditorService } from '../../../../../../workbench/services/editor/common/editorService.js';
import { IWorkbenchLayoutService } from '../../../../../../workbench/services/layout/browser/layoutService.js';
import { ISession } from '../../../../../../workbench/services/sessions/common/session.js';
import { ISessionEditorWorkingSetRestoreState, ISessionEditorWorkingSetService } from '../../../../layout/common/sessionEditorWorkingSet.js';
import { CloudProjectOverviewEditorInput } from '../../browser/cloudProjectOverviewEditor.js';
import { CloudProjectsPagesService } from '../../browser/cloudProjectsPagesService.js';
import { CloudProjectWorkersEditorInput } from '../../browser/cloudProjectWorkersEditor.js';

suite('Cloud Projects pages', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	function project(id: string, coordinator?: string): ICloudProject {
		return { projectId: id, name: `Project ${id}`, createdAt: '', updatedAt: '', coordinator: coordinator ? { sessionId: coordinator } : undefined, repositories: { mode: 'selected', repositories: [] } };
	}

	test('there is one tab per page and project, named after its project only when needed', () => {
		const overview = store.add(new CloudProjectOverviewEditorInput(project('a')));
		const plain = overview.getName();
		overview.update(project('a'), true);
		assert.deepStrictEqual({
			names: [plain, overview.getName(), overview.getTitle()],
			samePage: overview.matches(store.add(new CloudProjectOverviewEditorInput(project('a', 'later')))),
			otherProject: overview.matches(store.add(new CloudProjectOverviewEditorInput(project('b')))),
			otherPage: overview.matches(store.add(new CloudProjectWorkersEditorInput(project('a')))),
		}, {
			names: ['Overview', 'Overview - Project a', 'Overview - Project a'],
			samePage: true, otherProject: false, otherPage: false,
		});
	});

	function createService(options: { mayOpeningSend: boolean; shown?: string }) {
		const calls: string[] = [];
		const asSession = (resource: URI) => new class extends mock<ISession>() { override readonly resource = resource; };
		const shown = observableValue<ISession | undefined>('shown', options.shown ? asSession(getCloudProjectsCoordinatorResource(options.shown)) : undefined);
		const restoreState = observableValue<ISessionEditorWorkingSetRestoreState>('restore', { owner: undefined, restoring: false, applying: false });
		const service = new CloudProjectsPagesService(
			new class extends mock<ICloudProjectsService>() {
				override mayOpeningSend() { return options.mayOpeningSend; }
			},
			new class extends mock<ISessionsService>() {
				override readonly gridHost = new class extends mock<ISessionsService['gridHost']>() { override readonly session = shown; };
				override showSession(): void {
					calls.push('show chat');
					restoreState.set({ owner: undefined, restoring: true, applying: false }, undefined);
					setTimeout(() => {
						calls.push('tabs restored');
						restoreState.set({ owner: undefined, restoring: false, applying: false }, undefined);
					}, 5);
				}
			},
			new class extends mock<ISessionsManagementService>() { override getSession(resource: URI) { return asSession(resource); } },
			new class extends mock<ISessionEditorWorkingSetService>() { override readonly restoreState = restoreState; },
			new class extends mock<IWorkbenchLayoutService>() { override setPartHidden() { } },
			new class extends mock<IEditorGroupsService>() {
				override readonly mainPart = new class extends mock<IEditorPart>() { override readonly activeGroup = new class extends mock<IEditorGroup>() { }; } as IEditorGroupsService['mainPart'];
			},
			new class extends mock<IEditorService>() {
				override async openEditor(...args: unknown[]): Promise<undefined> { calls.push(`open ${(args[0] as EditorInput).getTitle()}`); }
			},
			new class extends mock<IChatWidgetService>() { },
		);
		return { service, calls };
	}

	async function openOverview(options: { mayOpeningSend: boolean; shown?: string }, coordinator?: string): Promise<string[]> {
		const { service, calls } = createService(options);
		const target = project('a', coordinator);
		await service.openPage(target, store.add(new CloudProjectOverviewEditorInput(target)));
		return calls;
	}

	test('a page opens once the tabs of its coordinator chat are back, and never shows a chat that could send', async () => {
		assert.deepStrictEqual({
			otherChatShown: await openOverview({ mayOpeningSend: false, shown: 'other' }, 's'),
			alreadyShown: await openOverview({ mayOpeningSend: false, shown: 's' }, 's'),
			mayOpeningSend: await openOverview({ mayOpeningSend: true }, 's'),
			noCoordinator: await openOverview({ mayOpeningSend: false }),
		}, {
			otherChatShown: ['show chat', 'tabs restored', 'open Overview - Project a'],
			alreadyShown: ['open Overview - Project a'],
			mayOpeningSend: ['open Overview - Project a'],
			noCoordinator: ['open Overview - Project a'],
		});
	});

	test('only the page asked for last is opened', async () => {
		const { service, calls } = createService({ mayOpeningSend: false });
		const target = project('a', 's');
		await Promise.all([
			service.openPage(target, store.add(new CloudProjectOverviewEditorInput(target))),
			service.openPage(target, store.add(new CloudProjectWorkersEditorInput(target))),
		]);
		assert.deepStrictEqual(calls.filter(call => call.startsWith('open')), ['open Workers - Project a']);
	});
});
