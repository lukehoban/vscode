/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { addDisposableListener, EventType, onDidRegisterWindow } from '../../../../../base/browser/dom.js';
import { mainWindow } from '../../../../../base/browser/window.js';
import { timeout } from '../../../../../base/common/async.js';
import { Event } from '../../../../../base/common/event.js';
import { Disposable } from '../../../../../base/common/lifecycle.js';
import { waitForState } from '../../../../../base/common/observable.js';
import { isEqual } from '../../../../../base/common/resources.js';
import { InstantiationType, registerSingleton } from '../../../../../platform/instantiation/common/extensions.js';
import { IWorkbenchContribution } from '../../../../../workbench/common/contributions.js';
import { EditorsOrder } from '../../../../../workbench/common/editor.js';
import { EditorInput } from '../../../../../workbench/common/editor/editorInput.js';
import { IChatWidgetService } from '../../../../../workbench/contrib/chat/browser/chat.js';
import { ISessionsService } from '../../../../../workbench/contrib/sessions/browser/sessionsService.js';
import { ICloudProjectSessionOpenRequest, ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { getCloudProjectsCoordinatorResource } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsChat.js';
import { getCloudProjectsSharedResource } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsShared.js';
import { getCloudProjectSessionTabTitle } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsWorkersPresentation.js';
import { IEditorGroupsService } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { IWorkbenchLayoutService, Parts } from '../../../../../workbench/services/layout/browser/layoutService.js';
import { ISessionsManagementService } from '../../../../../workbench/contrib/sessions/common/sessionsManagement.js';
import { ISessionEditorWorkingSetService } from '../../../layout/common/sessionEditorWorkingSet.js';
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
		await this._editorService.openEditor(input, { pinned: true }, this._editorGroupsService.mainPart.activeGroup);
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

	/** Prepares the side pane. Returns `false` when something else was opened in the meantime. Only a `requested` chat may send something or take focus. */
	private async _showCoordinatorBeside(project: ICloudProject, requested = false): Promise<boolean> {
		const open = ++this._lastOpen;
		const sessionId = project.coordinator?.sessionId;
		const resource = sessionId ? getCloudProjectsCoordinatorResource(sessionId) : undefined;
		if (sessionId && resource
			&& !isEqual(this._sessionsService.gridHost.session.get()?.resource, resource)
			&& this._sessionsManagementService.getSession(resource)
			&& (requested || !this._cloudProjectsService.mayOpeningSend(sessionId))
		) {
			this._sessionsService.showSession(resource, { preserveFocus: !requested });
		}
		// Switching chats restores the tabs that chat had, which replaces every open tab, so the new one has to wait for that.
		await timeout(0);
		await waitForState(this._editorWorkingSetService.restoreState, state => !state.restoring);
		if (open !== this._lastOpen) {
			return false;
		}
		this._layoutService.setPartHidden(false, Parts.EDITOR_PART);
		return true;
	}
}

// Eager, as it has to see the click that opens the first page.
registerSingleton(ICloudProjectsPagesService, CloudProjectsPagesService, InstantiationType.Eager);

/** Opens requested conversations, and keeps the page tabs in step with the listed projects. */
export class CloudProjectsPagesContribution extends Disposable implements IWorkbenchContribution {
	static readonly ID = 'sessions.contrib.cloudProjectsPages';

	constructor(
		@ICloudProjectsPagesService pagesService: ICloudProjectsPagesService,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IEditorService private readonly _editorService: IEditorService,
		@ICloudProjectsDraftsService private readonly _drafts: ICloudProjectsDraftsService,
	) {
		super();
		this._register(this._cloudProjectsService.onDidRequestOpenSession(request => void pagesService.openConversation(request)));
		this._register(this._cloudProjectsService.model.onDidChange(() => this._updateTabs()));
		this._register(this._editorService.onDidEditorsChange(() => this._updateTabs()));
		this._register(this._cloudProjectsService.onDidChangeEnabled(() => {
			if (!this._cloudProjectsService.enabled) {
				this._drafts.clear();
				void this._editorService.closeEditors(this._editorService.getEditors(EditorsOrder.SEQUENTIAL).filter(({ editor }) => editor instanceof CloudProjectPageEditorInput));
			}
		}));
		this._updateTabs();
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
