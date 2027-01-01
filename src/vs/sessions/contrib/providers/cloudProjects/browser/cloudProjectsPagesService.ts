/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { addDisposableListener, EventType, onDidRegisterWindow } from '../../../../../base/browser/dom.js';
import { mainWindow } from '../../../../../base/browser/window.js';
import { timeout } from '../../../../../base/common/async.js';
import { Event } from '../../../../../base/common/event.js';
import { Disposable, IDisposable } from '../../../../../base/common/lifecycle.js';
import { waitForState } from '../../../../../base/common/observable.js';
import { isEqual } from '../../../../../base/common/resources.js';
import { InstantiationType, registerSingleton } from '../../../../../platform/instantiation/common/extensions.js';
import { IWorkbenchContribution } from '../../../../../workbench/common/contributions.js';
import { EditorsOrder, GroupModelChangeKind } from '../../../../../workbench/common/editor.js';
import { EditorInput } from '../../../../../workbench/common/editor/editorInput.js';
import { IChatWidgetService } from '../../../../../workbench/contrib/chat/browser/chat.js';
import { ISessionsService } from '../../../../../workbench/contrib/sessions/browser/sessionsService.js';
import { ICloudProjectSessionOpenRequest, ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { getCloudProjectsCoordinatorResource } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsChat.js';
import { getCloudProjectsSharedResource } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsShared.js';
import { getCloudProjectSessionTabTitle } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsWorkersPresentation.js';
import { IEditorGroup, IEditorGroupsService } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { IWorkbenchLayoutService, Parts } from '../../../../../workbench/services/layout/browser/layoutService.js';
import { ISessionsManagementService } from '../../../../../workbench/contrib/sessions/common/sessionsManagement.js';
import { IAgentWorkbenchLayoutService } from '../../../../browser/workbench.js';
import { ISessionEditorWorkingSetService } from '../../../layout/common/sessionEditorWorkingSet.js';
import { CloudProjectOverviewEditorInput } from './cloudProjectOverviewEditor.js';
import { CloudProjectPageEditorInput } from './cloudProjectPageEditor.js';
import { CloudProjectSettingsEditorInput } from './cloudProjectSettingsEditorInput.js';
import { ICloudProjectsPagesService } from './cloudProjectsPages.js';
import { ICloudProjectsDraftsService } from './cloudProjectsDraftsService.js';

export class CloudProjectsPagesService extends Disposable implements ICloudProjectsPagesService {
	declare readonly _serviceBrand: undefined;

	private _lastOpen = 0;
	private _isPointerInput = false;

	get isPointerInput(): boolean { return this._isPointerInput; }

	constructor(
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@ISessionsService private readonly _sessionsService: ISessionsService,
		@ISessionsManagementService private readonly _sessionsManagementService: ISessionsManagementService,
		@ISessionEditorWorkingSetService private readonly _editorWorkingSetService: ISessionEditorWorkingSetService,
		@IWorkbenchLayoutService private readonly _layoutService: IWorkbenchLayoutService,
		@IEditorGroupsService private readonly _editorGroupsService: IEditorGroupsService,
		@IEditorService private readonly _editorService: IEditorService,
		@IChatWidgetService private readonly _chatWidgetService: IChatWidgetService,
	) {
		super();
		this._register(Event.runAndSubscribe(onDidRegisterWindow, ({ window, disposables }) => {
			disposables.add(addDisposableListener(window, EventType.POINTER_DOWN, () => this._isPointerInput = true, true));
			disposables.add(addDisposableListener(window, EventType.KEY_DOWN, () => this._isPointerInput = false, true));
		}, { window: mainWindow, disposables: this._store }));
	}

	async openPage(project: ICloudProject, input: EditorInput): Promise<void> {
		if (!await this._showCoordinatorBeside(project)) {
			input.dispose();
			return;
		}
		await this._editorService.openEditor(input, { pinned: true }, this._groupFor(input));
	}

	async openProject(project: ICloudProject): Promise<void> {
		if (!await this._showCoordinatorBeside(project, false, true)) {
			return;
		}
		const isChatShown = this._isCoordinatorShown(project);
		// The restored tabs include the one that was last in front, which is where the user left off.
		if (!isChatShown || !this._editorGroupsService.mainPart.activeGroup.activeEditor) {
			const overview = new CloudProjectOverviewEditorInput(project);
			await this._editorService.openEditor(overview, { pinned: true, preserveFocus: isChatShown }, this._groupFor(overview));
		}
	}

	/** A fixed tab stays in its group; anything else opens where the user is. */
	private _groupFor(input: EditorInput): IEditorGroup {
		const { groups, activeGroup } = this._editorGroupsService.mainPart;
		return groups.find(group => group.editors.some(editor => editor instanceof CloudProjectPageEditorInput && editor.isFixed && editor.matches(input))) ?? activeGroup;
	}

	private _isCoordinatorShown(project: ICloudProject): boolean {
		const sessionId = project.coordinator?.sessionId;
		return !!sessionId && isEqual(this._sessionsService.gridHost.session.get()?.resource, getCloudProjectsCoordinatorResource(sessionId));
	}

	async openChatBeside(project: ICloudProject, page: EditorInput): Promise<void> {
		// Showing the chat replaces the open tabs, which disposes the page, so it is opened anew.
		const input = page.copy();
		if (!await this._showCoordinatorBeside(project, true)) {
			input.dispose();
			return;
		}
		await this._editorService.openEditor(input, { pinned: true, preserveFocus: true }, this._editorGroupsService.mainPart.activeGroup);
	}

	async openConversation(request: ICloudProjectSessionOpenRequest): Promise<void> {
		const { project, sessionId, shared } = request;
		const resource = shared ? getCloudProjectsSharedResource(sessionId) : getCloudProjectsCoordinatorResource(sessionId);
		if (!shared && sessionId === project.coordinator?.sessionId && this._sessionsManagementService.getSession(resource)) {
			this._lastOpen++;
			await this._sessionsService.openSession(resource);
			return;
		}
		if (await this._showCoordinatorBeside(project)) {
			await this._chatWidgetService.openSession(resource, this._editorGroupsService.mainPart.activeGroup, { pinned: true, title: { fallback: getCloudProjectSessionTabTitle(request.title, project.name) } });
		}
	}

	/** Prepares the side pane. Returns `false` when something else was opened in the meantime. Only a `requested` chat may send something. */
	private async _showCoordinatorBeside(project: ICloudProject, requested = false, focusChat = requested): Promise<boolean> {
		const open = ++this._lastOpen;
		const sessionId = project.coordinator?.sessionId;
		const resource = sessionId ? getCloudProjectsCoordinatorResource(sessionId) : undefined;
		let wasHidden = false;
		const keepOnScreen = this._keepEditorPartOnScreen(() => {
			wasHidden = true;
			return open === this._lastOpen;
		});
		try {
			if (sessionId && resource
				&& (focusChat || !this._isCoordinatorShown(project))
				&& this._sessionsManagementService.getSession(resource)
				&& (requested || !this._cloudProjectsService.mayOpeningSend(sessionId))
			) {
				this._sessionsService.showSession(resource, { preserveFocus: !focusChat });
			}
			// Switching chats restores the tabs that chat had, which replaces every open tab, so the new one has to wait for that.
			await timeout(0);
			await waitForState(this._editorWorkingSetService.restoreState, state => !state.restoring);
		} finally {
			keepOnScreen.dispose();
		}
		if (open !== this._lastOpen) {
			return false;
		}
		if (wasHidden) {
			// The chat only remembers changes made after its restore, so what was revealed during it is revealed once more.
			this._layoutService.setPartHidden(true, Parts.EDITOR_PART);
		}
		this._layoutService.setPartHidden(false, Parts.EDITOR_PART);
		return true;
	}

	/** Showing a chat whose side pane was closed hides the side pane. A page needs it, so an open one is back before the next frame. */
	private _keepEditorPartOnScreen(isOpening: () => boolean): IDisposable {
		if (!this._layoutService.isVisible(Parts.EDITOR_PART, mainWindow)) {
			return Disposable.None;
		}
		return this._layoutService.onDidChangePartVisibility(event => {
			if (event.partId === Parts.EDITOR_PART && !event.visible) {
				queueMicrotask(() => {
					if (isOpening()) {
						this._layoutService.setPartHidden(false, Parts.EDITOR_PART);
					}
				});
			}
		});
	}
}

// Eager, as it has to see the click that opens the first page.
registerSingleton(ICloudProjectsPagesService, CloudProjectsPagesService, InstantiationType.Eager);

/** Opens requested conversations, keeps the page tabs in step with the listed projects, and closes the side pane with its last tab. */
export class CloudProjectsPagesContribution extends Disposable implements IWorkbenchContribution {
	static readonly ID = 'sessions.contrib.cloudProjectsPages';

	constructor(
		@ICloudProjectsPagesService pagesService: ICloudProjectsPagesService,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IEditorService private readonly _editorService: IEditorService,
		@ICloudProjectsDraftsService private readonly _drafts: ICloudProjectsDraftsService,
		@ISessionsService private readonly _sessionsService: ISessionsService,
		@ISessionEditorWorkingSetService private readonly _editorWorkingSetService: ISessionEditorWorkingSetService,
		@IEditorGroupsService private readonly _editorGroupsService: IEditorGroupsService,
		@IAgentWorkbenchLayoutService private readonly _layoutService: IAgentWorkbenchLayoutService,
	) {
		super();
		this._register(this._cloudProjectsService.onDidRequestOpenSession(request => void pagesService.openConversation(request)));
		this._register(this._cloudProjectsService.model.onDidChange(() => this._updateTabs()));
		this._register(this._editorService.onDidEditorsChange(({ event }) => {
			this._updateTabs();
			if (event.kind === GroupModelChangeKind.EDITOR_CLOSE) {
				this._closeEmptySidePane();
			}
		}));
		this._register(this._cloudProjectsService.onDidChangeEnabled(() => {
			if (!this._cloudProjectsService.enabled) {
				this._drafts.clear();
				this._editorService.editors.forEach(editor => editor instanceof CloudProjectPageEditorInput && editor.setFixed(false));
				void this._editorService.closeEditors(this._editorService.getEditors(EditorsOrder.SEQUENTIAL).filter(({ editor }) => editor instanceof CloudProjectPageEditorInput));
			}
		}));
		this._updateTabs();
	}

	/**
	 * Closes the side pane once its last tab is closed. The layout strategies do so for sessions with a workspace and for
	 * quick chats, but a coordinator chat is neither. As there, tabs that are replaced while switching chats don't count,
	 * and neither does a side pane that several sessions share.
	 */
	private _closeEmptySidePane(): void {
		if (this._cloudProjectsService.enabled
			&& this._editorGroupsService.mainPart.groups.every(group => group.isEmpty)
			&& !this._editorWorkingSetService.restoreState.get().restoring
			&& !this._layoutService.isEditorPartAutoVisibilitySuppressed()
			&& this._sessionsService.slotPanes.get().length <= 1
			&& !this._layoutService.isVisible(Parts.AUXILIARYBAR_PART)
		) {
			this._layoutService.hideSidePane();
		}
	}

	private _updateTabs(): void {
		const editors = this._editorService.editors;
		const pages = editors.filter(editor => editor instanceof CloudProjectPageEditorInput);
		const settings = editors.filter(editor => editor instanceof CloudProjectSettingsEditorInput).filter(input => input.projectId !== undefined);
		const state = this._cloudProjectsService.model.state;
		const listed = state.kind === 'ready' ? [...state.projects, ...state.shared] : [];
		if (state.kind === 'ready' && !state.sharedUnavailable && !state.sharedTruncated) {
			// What was typed for a project that is gone is not kept. A partial shared list can't tell gone from unlisted.
			this._drafts.retainProjects(new Set(listed.map(project => project.projectId)));
		}
		// The project is only named in the tabs when they would be ambiguous without it; the page itself always names it.
		const showProjectName = new Set([...pages, ...settings].map(page => page.projectId)).size > 1;
		for (const page of pages) {
			page.update(listed.find(project => project.projectId === page.project.projectId) ?? page.project, showProjectName);
		}
		for (const input of settings) {
			input.updateLabel(listed.find(project => project.projectId === input.projectId)?.name, showProjectName);
		}
	}
}
