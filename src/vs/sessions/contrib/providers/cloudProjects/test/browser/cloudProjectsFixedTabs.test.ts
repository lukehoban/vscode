/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { mainWindow } from '../../../../../../base/browser/window.js';
import { timeout } from '../../../../../../base/common/async.js';
import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable, toDisposable } from '../../../../../../base/common/lifecycle.js';
import { observableValue } from '../../../../../../base/common/observable.js';
import { URI } from '../../../../../../base/common/uri.js';
import { mock } from '../../../../../../base/test/common/mock.js';
import { runWithFakedTimers } from '../../../../../../base/test/common/timeTravelScheduler.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../base/test/common/utils.js';
import { TestConfigurationService } from '../../../../../../platform/configuration/test/common/testConfigurationService.js';
import { EditorInputCapabilities, IEditorPartOptions } from '../../../../../../workbench/common/editor.js';
import { EditorInput } from '../../../../../../workbench/common/editor/editorInput.js';
import { ISessionsService } from '../../../../../../workbench/contrib/sessions/browser/sessionsService.js';
import { CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING } from '../../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { ISession } from '../../../../../../workbench/services/sessions/common/session.js';
import { ICloudProjectsService } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { getCloudProjectsCoordinatorResource } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsChat.js';
import { IEditorGroup, IEditorGroupsService, IEditorPart } from '../../../../../../workbench/services/editor/common/editorGroupsService.js';
import { IEditorService } from '../../../../../../workbench/services/editor/common/editorService.js';
import { IPartVisibilityChangeEvent, Parts } from '../../../../../../workbench/services/layout/browser/layoutService.js';
import { IAgentWorkbenchLayoutService } from '../../../../../browser/workbench.js';
import { ISessionEditorWorkingSetRestoreState, ISessionEditorWorkingSetService } from '../../../../layout/common/sessionEditorWorkingSet.js';
import { CloudProjectInboxEditorInput } from '../../browser/cloudProjectInboxEditor.js';
import { CloudProjectLibraryEditorInput } from '../../browser/cloudProjectLibraryEditor.js';
import { CloudProjectsFixedTabsContribution } from '../../browser/cloudProjectsFixedTabs.js';
import { ICloudProjectsInboxCountsService } from '../../browser/cloudProjectsInboxCounts.js';

suite('Cloud Projects fixed tabs', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	function project(id: string): ICloudProject {
		return { projectId: id, name: `Project ${id}`, createdAt: '', updatedAt: '', coordinator: { sessionId: `chat-${id}` }, repositories: { mode: 'selected', repositories: [] } };
	}

	function create(options: { flat?: boolean; sidePaneClosed?: boolean } = {}) {
		const editors: EditorInput[] = [];
		const session = (resource: URI) => new class extends mock<ISession>() { override readonly resource = resource; };
		const shown = observableValue<ISession | undefined>('shown', undefined);
		const restoreState = observableValue<ISessionEditorWorkingSetRestoreState>('restore', { owner: undefined, restoring: false, applying: false });
		const partVisibility = store.add(new Emitter<IPartVisibilityChangeEvent>());
		const counts = observableValue<ReadonlyMap<string, number>>('counts', new Map());
		let wrapped = false;
		let sidePaneVisible = !options.sidePaneClosed;
		store.add(new CloudProjectsFixedTabsContribution(
			new TestConfigurationService({ [CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING]: options.flat ?? true }),
			new class extends mock<ICloudProjectsService>() {
				override readonly enabled = true;
				override readonly onDidChangeEnabled = Event.None;
				override readonly model = new class extends mock<ICloudProjectsService['model']>() {
					override readonly onDidChange = Event.None;
					override get state(): ICloudProjectsService['model']['state'] { return { kind: 'ready', writable: true, projects: [project('a'), project('b')], shared: [], sharedUnavailable: false, sharedTruncated: false }; }
				} as ICloudProjectsService['model'];
			},
			new class extends mock<ISessionsService>() {
				override readonly gridHost = new class extends mock<ISessionsService['gridHost']>() { override readonly session = shown; };
			},
			new class extends mock<ISessionEditorWorkingSetService>() { override readonly restoreState = restoreState; },
			new class extends mock<IEditorGroupsService>() {
				override readonly mainPart = new class extends mock<IEditorPart>() {
					override enforcePartOptions(partOptions: IEditorPartOptions) {
						wrapped = partOptions.wrapTabs === true;
						return toDisposable(() => wrapped = false);
					}
					override readonly groups = [new class extends mock<IEditorGroup>() {
						override readonly editors = editors;
						override getIndexOfEditor(editor: EditorInput) { return editors.indexOf(editor); }
						override async openEditor(editor: EditorInput, editorOptions?: { index?: number }) {
							editors.splice(editorOptions?.index ?? editors.length, 0, store.add(editor));
							return undefined;
						}
						override moveEditor(editor: EditorInput, _target: IEditorGroup, editorOptions?: { index?: number }) {
							editors.splice(editors.indexOf(editor), 1);
							editors.splice(editorOptions?.index ?? editors.length, 0, editor);
							return true;
						}
					}];
				} as IEditorGroupsService['mainPart'];
			},
			new class extends mock<IEditorService>() { override readonly onDidEditorsChange = Event.None; },
			new class extends mock<IAgentWorkbenchLayoutService>() {
				override readonly onDidChangePartVisibility = partVisibility.event;
				override readonly mainContainer = mainWindow.document.createElement('div');
				override isVisible() { return sidePaneVisible; }
				override suppressEditorPartAutoVisibility() { return Disposable.None; }
			},
			new class extends mock<ICloudProjectsInboxCountsService>() {
				override readonly counts = counts;
				override keepFresh() { return Disposable.None; }
			},
		));
		return {
			editors,
			counts,
			isWrapped: () => wrapped,
			tabs: () => editors.map(editor => `${editor.getTitle()}${editor.hasCapability(EditorInputCapabilities.CannotClose) ? ' (fixed)' : ''}`),
			show: async (chat: string | undefined) => {
				shown.set(chat ? session(getCloudProjectsCoordinatorResource(chat)) : undefined, undefined);
				await timeout(1);
			},
			showWithoutWaiting: () => shown.set(undefined, undefined),
			openSidePane: async () => {
				sidePaneVisible = true;
				partVisibility.fire({ partId: Parts.EDITOR_PART, visible: true });
				await timeout(1);
			},
		};
	}

	const fixedTabsOfA = ['Overview - Project a (fixed)', 'Inbox - Project a (fixed)', 'Workers - Project a (fixed)', 'Library - Project a (fixed)', 'Automations - Project a (fixed)'];

	test('a project chat gets its pages first, in order and not closable, reusing the ones that were restored', () => runWithFakedTimers({}, async () => {
		const { editors, tabs, show } = create();
		editors.push(store.add(new CloudProjectInboxEditorInput(project('a'))), store.add(new CloudProjectLibraryEditorInput(project('a'))));
		await show('chat-a');
		assert.deepStrictEqual(tabs(), fixedTabsOfA);
	}));

	test('tabs can be replaced as soon as another chat is shown, and other chats get none', () => runWithFakedTimers({}, async () => {
		const { editors, tabs, show, showWithoutWaiting } = create();
		await show('chat-a');
		showWithoutWaiting();
		const left = tabs();
		editors.length = 0;
		await show('worker-of-a');
		assert.deepStrictEqual({ left, otherChat: tabs() }, { left: fixedTabsOfA.map(tab => tab.replace(' (fixed)', '')), otherChat: [] });
	}));

	test('the Inbox tab shows and speaks how many items wait, and only when there are some', () => runWithFakedTimers({}, async () => {
		const { editors, counts, show } = create();
		counts.set(new Map([['a', 3], ['b', 7]]), undefined);
		await show('chat-a');
		const waiting = [editors[1].getName(), editors[1].getAriaLabel()];
		counts.set(new Map(), undefined);
		assert.deepStrictEqual({ waiting, none: [editors[1].getName(), editors[1].getAriaLabel()] }, {
			waiting: ['Inbox (3)', 'Inbox - Project a, 3 items need attention'],
			none: ['Inbox', 'Inbox - Project a'],
		});
	}));

	test('tabs wrap only while a project chat is shown', () => runWithFakedTimers({}, async () => {
		const { isWrapped, show } = create();
		const before = isWrapped();
		await show('chat-a');
		const shown = isWrapped();
		await show('worker-of-a');
		assert.deepStrictEqual({ before, shown, after: isWrapped() }, { before: false, shown: true, after: false });
	}));

	test('nothing is opened while the side pane is closed or the setting is off', () => runWithFakedTimers({}, async () => {
		const closed = create({ sidePaneClosed: true });
		await closed.show('chat-a');
		const whileClosed = closed.tabs();
		await closed.openSidePane();
		const off = create({ flat: false });
		await off.show('chat-a');
		assert.deepStrictEqual({ whileClosed, opened: closed.tabs(), off: off.tabs() }, { whileClosed: [], opened: fixedTabsOfA, off: [] });
	}));
});
