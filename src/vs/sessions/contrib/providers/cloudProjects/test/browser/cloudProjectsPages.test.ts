/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { mainWindow } from '../../../../../../base/browser/window.js';
import { CancellationToken } from '../../../../../../base/common/cancellation.js';
import { Emitter, Event } from '../../../../../../base/common/event.js';
import { toDisposable } from '../../../../../../base/common/lifecycle.js';
import { constObservable, observableValue } from '../../../../../../base/common/observable.js';
import { URI } from '../../../../../../base/common/uri.js';
import { mock } from '../../../../../../base/test/common/mock.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../base/test/common/utils.js';
import { IInstantiationService } from '../../../../../../platform/instantiation/common/instantiation.js';
import { InMemoryStorageService } from '../../../../../../platform/storage/common/storage.js';
import { NullTelemetryService } from '../../../../../../platform/telemetry/common/telemetryUtils.js';
import { TestThemeService } from '../../../../../../platform/theme/test/common/testThemeService.js';
import { GroupModelChangeKind } from '../../../../../../workbench/common/editor.js';
import { EditorInput } from '../../../../../../workbench/common/editor/editorInput.js';
import { IChatWidgetService } from '../../../../../../workbench/contrib/chat/browser/chat.js';
import { ISessionsService } from '../../../../../../workbench/contrib/sessions/browser/sessionsService.js';
import { ISessionsManagementService } from '../../../../../../workbench/contrib/sessions/common/sessionsManagement.js';
import { ICloudProjectsService } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { getCloudProjectsCoordinatorResource } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsChat.js';
import { ICloudProjectsManagement } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsManagement.js';
import { CloudProjectsModel } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsModel.js';
import { IEditorGroup, IEditorGroupsService, IEditorPart } from '../../../../../../workbench/services/editor/common/editorGroupsService.js';
import { IEditorsChangeEvent, IEditorService } from '../../../../../../workbench/services/editor/common/editorService.js';
import { IPartVisibilityChangeEvent, IWorkbenchLayoutService, Parts } from '../../../../../../workbench/services/layout/browser/layoutService.js';
import { ISession } from '../../../../../../workbench/services/sessions/common/session.js';
import { ISessionGridPane } from '../../../../../../workbench/services/sessions/browser/sessionGridPane.js';
import { IAgentWorkbenchLayoutService } from '../../../../../browser/workbench.js';
import { ISessionEditorWorkingSetRestoreState, ISessionEditorWorkingSetService } from '../../../../layout/common/sessionEditorWorkingSet.js';
import { CloudProjectChatNotice } from '../../browser/cloudProjectChatNotice.js';
import { CloudProjectOverviewEditor, CloudProjectOverviewEditorInput } from '../../browser/cloudProjectOverviewEditor.js';
import { ICloudProjectsPagesService } from '../../browser/cloudProjectsPages.js';
import { ICloudProjectsDraftsService } from '../../browser/cloudProjectsDraftsService.js';
import { CloudProjectSettingsEditorInput } from '../../browser/cloudProjectSettingsEditorInput.js';
import { CloudProjectsPagesContribution, CloudProjectsPagesService } from '../../browser/cloudProjectsPagesService.js';
import { CloudProjectWorkersEditor, CloudProjectWorkersEditorInput } from '../../browser/cloudProjectWorkersEditor.js';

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

	test('tabs name their project only when pages of several projects are open, settings included', () => {
		const editorsChanged = store.add(new Emitter<IEditorsChangeEvent>());
		const change: IEditorsChangeEvent = { groupId: 0, event: { kind: GroupModelChangeKind.EDITOR_OPEN } };
		const settings = (id: string) => store.add(new CloudProjectSettingsEditorInput({ kind: 'project', project: project(id), shared: false }));
		const account = store.add(new CloudProjectSettingsEditorInput({ kind: 'account' }));
		let editors: EditorInput[] = [store.add(new CloudProjectOverviewEditorInput(project('a'))), settings('a'), account];
		store.add(new CloudProjectsPagesContribution(
			new class extends mock<CloudProjectsPagesService>() { },
			new class extends mock<ICloudProjectsService>() {
				override readonly onDidRequestOpenSession = Event.None;
				override readonly onDidChangeEnabled = Event.None;
				override readonly model = new class extends mock<ICloudProjectsService['model']>() {
					override readonly onDidChange = Event.None;
					override get state(): ICloudProjectsService['model']['state'] { return { kind: 'ready', writable: true, projects: [{ ...project('a'), name: 'Renamed' }], shared: [], sharedUnavailable: false, sharedTruncated: false }; }
				} as ICloudProjectsService['model'];
			},
			new class extends mock<IEditorService>() {
				override readonly onDidEditorsChange = editorsChanged.event;
				override get editors() { return editors; }
			},
			new class extends mock<ICloudProjectsDraftsService>() {
				override retainProjects(): void { }
			},
			new class extends mock<ISessionsService>() { },
			new class extends mock<ISessionEditorWorkingSetService>() { },
			new class extends mock<IEditorGroupsService>() { },
			new class extends mock<IAgentWorkbenchLayoutService>() { },
		));
		const names = () => editors.map(editor => editor.getName());
		const one = names();
		editors = [...editors, settings('b')];
		editorsChanged.fire(change);
		const two = names();
		editors = editors.slice(0, 3);
		editorsChanged.fire(change);
		assert.deepStrictEqual({ one, two, oneAgain: names(), tooltips: editors.map(editor => editor.getTitle()) }, {
			one: ['Overview', 'Settings', 'Account Settings'],
			two: ['Overview - Renamed', 'Settings - Renamed', 'Account Settings', 'Settings - Project b'],
			oneAgain: ['Overview', 'Settings', 'Account Settings'],
			tooltips: ['Overview - Renamed', 'Settings - Renamed', 'Cloud Projects Account Settings'],
		});
	});

	function sidePaneAfterClosingTab(options: { enabled?: boolean; tabsLeft?: number; auxiliaryBar?: boolean; switchingChats?: boolean; suppressed?: boolean; sessions?: number } = {}): string {
		const editorsChanged = store.add(new Emitter<IEditorsChangeEvent>());
		let sidePane = 'open';
		store.add(new CloudProjectsPagesContribution(
			new class extends mock<CloudProjectsPagesService>() { },
			new class extends mock<ICloudProjectsService>() {
				override readonly enabled = options.enabled ?? true;
				override readonly onDidRequestOpenSession = Event.None;
				override readonly onDidChangeEnabled = Event.None;
				override readonly model = store.add(new CloudProjectsModel(() => new class extends mock<ICloudProjectsManagement>() { }));
			},
			new class extends mock<IEditorService>() {
				override readonly onDidEditorsChange = editorsChanged.event;
				override readonly editors = [];
			},
			new class extends mock<ICloudProjectsDraftsService>() { },
			new class extends mock<ISessionsService>() {
				override readonly slotPanes = constObservable(Array.from({ length: options.sessions ?? 1 }, () => new class extends mock<ISessionGridPane>() { }));
			},
			new class extends mock<ISessionEditorWorkingSetService>() {
				override readonly restoreState = constObservable({ owner: undefined, restoring: !!options.switchingChats, applying: false });
			},
			new class extends mock<IEditorGroupsService>() {
				override readonly mainPart = new class extends mock<IEditorPart>() {
					override readonly groups = [new class extends mock<IEditorGroup>() { override readonly isEmpty = !options.tabsLeft; }];
				} as IEditorGroupsService['mainPart'];
			},
			new class extends mock<IAgentWorkbenchLayoutService>() {
				override isEditorPartAutoVisibilitySuppressed() { return !!options.suppressed; }
				override isVisible(part: Parts) { return part === Parts.AUXILIARYBAR_PART && !!options.auxiliaryBar; }
				override hideSidePane() { sidePane = 'closed'; }
			},
		));
		editorsChanged.fire({ groupId: 0, event: { kind: GroupModelChangeKind.EDITOR_OPEN } });
		assert.strictEqual(sidePane, 'open');
		editorsChanged.fire({ groupId: 0, event: { kind: GroupModelChangeKind.EDITOR_CLOSE } });
		return sidePane;
	}

	test('closing the last tab closes the side pane', () => {
		assert.deepStrictEqual({
			lastTab: sidePaneAfterClosingTab(),
			anotherTabLeft: sidePaneAfterClosingTab({ tabsLeft: 1 }),
			cloudProjectsOff: sidePaneAfterClosingTab({ enabled: false }),
		}, { lastTab: 'closed', anotherTabLeft: 'open', cloudProjectsOff: 'open' });
	});

	test('the side pane stays open while it shows other content or is shared by several sessions', () => {
		assert.deepStrictEqual({
			auxiliaryBar: sidePaneAfterClosingTab({ auxiliaryBar: true }),
			severalSessions: sidePaneAfterClosingTab({ sessions: 2 }),
		}, { auxiliaryBar: 'open', severalSessions: 'open' });
	});

	test('the side pane stays open when a chat switch or code replaces the tabs', () => {
		assert.deepStrictEqual({
			switchingChats: sidePaneAfterClosingTab({ switchingChats: true }),
			suppressed: sidePaneAfterClosingTab({ suppressed: true }),
		}, { switchingChats: 'open', suppressed: 'open' });
	});

	function createService(options: { mayOpeningSend: boolean; shown?: string; sidePane?: 'open' | 'closed'; hasTabs?: boolean }) {
		const calls: string[] = [];
		const partVisibility = store.add(new Emitter<IPartVisibilityChangeEvent>());
		let sidePaneVisible = options.sidePane === 'open';
		const asSession = (resource: URI) => new class extends mock<ISession>() { override readonly resource = resource; };
		const shown = observableValue<ISession | undefined>('shown', options.shown ? asSession(getCloudProjectsCoordinatorResource(options.shown)) : undefined);
		const restoreState = observableValue<ISessionEditorWorkingSetRestoreState>('restore', { owner: undefined, restoring: false, applying: false });
		const service = store.add(new CloudProjectsPagesService(
			new class extends mock<ICloudProjectsService>() {
				override mayOpeningSend() { return options.mayOpeningSend; }
			},
			new class extends mock<ISessionsService>() {
				override readonly gridHost = new class extends mock<ISessionsService['gridHost']>() { override readonly session = shown; };
				override showSession(resource: URI, showOptions?: { preserveFocus?: boolean }): void {
					calls.push(showOptions?.preserveFocus ? 'show chat' : 'show and focus chat');
					shown.set(asSession(resource), undefined);
					restoreState.set({ owner: undefined, restoring: true, applying: false }, undefined);
					if (sidePaneVisible) {
						sidePaneVisible = false;
						partVisibility.fire({ partId: Parts.EDITOR_PART, visible: false });
					}
					setTimeout(() => {
						calls.push(options.sidePane ? `tabs restored, side pane ${sidePaneVisible ? 'open' : 'closed'}` : 'tabs restored');
						restoreState.set({ owner: undefined, restoring: false, applying: false }, undefined);
					}, 5);
				}
			},
			new class extends mock<ISessionsManagementService>() { override getSession(resource: URI) { return asSession(resource); } },
			new class extends mock<ISessionEditorWorkingSetService>() { override readonly restoreState = restoreState; },
			new class extends mock<IWorkbenchLayoutService>() {
				override readonly onDidChangePartVisibility = partVisibility.event;
				override isVisible() { return sidePaneVisible; }
				override setPartHidden(hidden: boolean) {
					if (sidePaneVisible === hidden) {
						sidePaneVisible = !hidden;
						if (options.sidePane && !restoreState.get().restoring) {
							calls.push(`remember side pane ${hidden ? 'closed' : 'open'}`);
						}
					}
				}
			},
			new class extends mock<IEditorGroupsService>() {
				override readonly mainPart = new class extends mock<IEditorPart>() {
					override readonly groups = [];
					override readonly activeGroup = new class extends mock<IEditorGroup>() { override readonly activeEditor = options.hasTabs ? store.add(new CloudProjectOverviewEditorInput(project('a'))) : null; };
				} as IEditorGroupsService['mainPart'];
			},
			new class extends mock<IEditorService>() {
				override async openEditor(...args: unknown[]): Promise<undefined> { calls.push(`open ${store.add(args[0] as EditorInput).getTitle()}`); }
			},
			new class extends mock<IChatWidgetService>() { },
		));
		return { service, calls };
	}

	async function openOverview(options: { mayOpeningSend: boolean; shown?: string; sidePane?: 'open' | 'closed' }, coordinator?: string): Promise<string[]> {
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

	test('opening a project shows its chat with the tabs it had, or only the Overview when the chat could send', async () => {
		const openProject = async (options: Parameters<typeof createService>[0], coordinator?: string) => {
			const { service, calls } = createService(options);
			await service.openProject(project('a', coordinator));
			return calls;
		};
		assert.deepStrictEqual({
			firstTime: await openProject({ mayOpeningSend: false }, 's'),
			hasTabs: await openProject({ mayOpeningSend: false, hasTabs: true }, 's'),
			mayOpeningSend: await openProject({ mayOpeningSend: true, shown: 'other', hasTabs: true }, 's'),
			noCoordinator: await openProject({ mayOpeningSend: false }),
		}, {
			firstTime: ['show and focus chat', 'tabs restored', 'open Overview - Project a'],
			hasTabs: ['show and focus chat', 'tabs restored'],
			mayOpeningSend: ['open Overview - Project a'],
			noCoordinator: ['open Overview - Project a'],
		});
	});

	test('an open side pane stays on screen while a page opens beside a chat whose side pane was closed', async () => {
		assert.deepStrictEqual({
			open: await openOverview({ mayOpeningSend: false, sidePane: 'open' }, 's'),
			closed: await openOverview({ mayOpeningSend: false, sidePane: 'closed' }, 's'),
		}, {
			open: ['show chat', 'tabs restored, side pane open', 'remember side pane closed', 'remember side pane open', 'open Overview - Project a'],
			closed: ['show chat', 'tabs restored, side pane closed', 'remember side pane open', 'open Overview - Project a'],
		});
	});

	test('the chat is shown despite undelivered messages when the user asks for it, with the page still beside it', async () => {
		const { service, calls } = createService({ mayOpeningSend: true });
		const target = project('a', 's');
		await service.openChatBeside(target, store.add(new CloudProjectOverviewEditorInput(target)));
		assert.deepStrictEqual(calls, ['show and focus chat', 'tabs restored', 'open Overview - Project a']);
	});

	test('a page explains that its chat is held back only while that is so, and opens it from the button', () => {
		const target = project('a', 's');
		let wouldSend: boolean | undefined;
		const sendCheck = store.add(new Emitter<void>());
		const shown = observableValue<ISession | undefined>('shown', undefined);
		const restored = observableValue('restored', false);
		const restoreState = observableValue<ISessionEditorWorkingSetRestoreState>('restore', { owner: undefined, restoring: false, applying: false });
		const opened: string[] = [];
		let pageFocused = 0;
		const parent = document.createElement('div');
		document.body.appendChild(parent);
		store.add(toDisposable(() => parent.remove()));
		const notice = store.add(new CloudProjectChatNotice(
			parent,
			() => pageFocused++,
			new class extends mock<ICloudProjectsService>() {
				override readonly model = store.add(new CloudProjectsModel(() => new class extends mock<ICloudProjectsManagement>() { }));
				override readonly onDidChangeSendCheck = sendCheck.event;
				override wouldOpeningSend() { return wouldSend; }
			},
			new class extends mock<ICloudProjectsPagesService>() {
				override async openChatBeside(opening: ICloudProject) {
					opened.push(opening.projectId);
					shown.set(new class extends mock<ISession>() { override readonly resource = getCloudProjectsCoordinatorResource('s'); }, undefined);
				}
			},
			new class extends mock<ISessionsService>() {
				override readonly initialRestoreComplete = restored;
				override readonly gridHost = new class extends mock<ISessionsService['gridHost']>() { override readonly session = shown; };
			},
			new class extends mock<ISessionsManagementService>() {
				override readonly onDidChangeSessions = Event.None;
				override getSession(resource: URI) { return new class extends mock<ISession>() { override readonly resource = resource; }; }
			},
			new class extends mock<ISessionEditorWorkingSetService>() { override readonly restoreState = restoreState; },
		));
		const button = () => parent.getElementsByClassName('monaco-button')[0] as HTMLElement | undefined;
		const set = (value: boolean | undefined) => { wouldSend = value; sendCheck.fire(); return !!button(); };

		notice.setPage({ input: store.add(new CloudProjectOverviewEditorInput(target)), project: target });
		set(true);
		const whileRestoring = !!button();
		restored.set(true, undefined);
		const undelivered = !!button();
		const unknown = set(undefined);
		set(true);
		button()!.focus();
		const delivered = set(false);
		const pageFocusedAfterDelivery = pageFocused;
		set(true);
		button()!.focus();
		button()!.click();
		assert.deepStrictEqual(
			{ whileRestoring, undelivered, unknown, delivered, pageFocusedAfterDelivery, opened, noticeBesideChat: !!button(), pageFocused },
			{ whileRestoring: false, undelivered: true, unknown: false, delivered: false, pageFocusedAfterDelivery: 1, opened: ['a'], noticeBesideChat: false, pageFocused: 1 });
	});

	test('only an Overview the user opened or selected counts as looked at, not a restored one', async () => {
		const looked: string[] = [];
		const restoreState = observableValue<ISessionEditorWorkingSetRestoreState>('restore', { owner: undefined, restoring: false, applying: false });
		let windowRestored = false;
		const editor = store.add(new CloudProjectOverviewEditor(
			new class extends mock<IEditorGroup>() { },
			NullTelemetryService,
			new TestThemeService(),
			store.add(new InMemoryStorageService()),
			new class extends mock<IInstantiationService>() {
				override createInstance = ((ctor: unknown, _container: HTMLElement, shown: ICloudProject) => ctor === CloudProjectChatNotice
					? { setPage() { }, dispose() { } }
					: { look: () => looked.push(shown.projectId), focus() { }, dispose() { } }) as IInstantiationService['createInstance'];
			},
			new class extends mock<ICloudProjectsPagesService>() { },
			new class extends mock<IWorkbenchLayoutService>() { override isRestored() { return windowRestored; } },
			new class extends mock<ISessionEditorWorkingSetService>() { override readonly restoreState = restoreState; },
		));
		editor.create(document.createElement('div'));
		const show = async (id: string) => editor.setInput(store.add(new CloudProjectOverviewEditorInput(project(id))), undefined, {}, CancellationToken.None);

		await show('reload');
		windowRestored = true;
		restoreState.set({ owner: undefined, restoring: true, applying: true }, undefined);
		await show('chat switch');
		restoreState.set({ owner: undefined, restoring: false, applying: false }, undefined);
		const restored = [...looked];
		editor.setOptions(undefined);
		await show('opened');
		assert.deepStrictEqual({ restored, looked }, { restored: [], looked: ['chat switch', 'opened'] });
	});

	test('a page opened with the pointer takes focus itself, one opened with the keyboard focuses its first control', async () => {
		const { service } = createService({ mayOpeningSend: false });
		const editor = store.add(new CloudProjectWorkersEditor(
			new class extends mock<IEditorGroup>() { },
			NullTelemetryService,
			new TestThemeService(),
			store.add(new InMemoryStorageService()),
			new class extends mock<IInstantiationService>() {
				override createInstance = ((ctor: unknown, container: HTMLElement) => {
					if (ctor === CloudProjectChatNotice) {
						return { setPage() { }, dispose() { } };
					}
					const control = document.createElement('button');
					control.textContent = 'First control';
					container.appendChild(control);
					return { focus: () => control.focus(), dispose() { } };
				}) as IInstantiationService['createInstance'];
			},
			service,
		));
		const parent = document.createElement('div');
		document.body.appendChild(parent);
		store.add(toDisposable(() => parent.remove()));
		editor.create(parent);
		await editor.setInput(store.add(new CloudProjectWorkersEditorInput(project('a'))), undefined, {}, CancellationToken.None);
		const focused = (event: UIEvent) => {
			mainWindow.dispatchEvent(event);
			editor.focus();
			return document.activeElement?.getAttribute('aria-label') ?? document.activeElement?.textContent;
		};
		assert.deepStrictEqual({
			pointer: focused(new PointerEvent('pointerdown')),
			keyboard: focused(new KeyboardEvent('keydown')),
			pointerAgain: focused(new PointerEvent('pointerdown')),
		}, { pointer: 'Workers - Project a', keyboard: 'First control', pointerAgain: 'Workers - Project a' });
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
