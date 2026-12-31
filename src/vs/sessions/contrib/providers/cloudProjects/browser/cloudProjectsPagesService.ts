/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { timeout } from '../../../../../base/common/async.js';
import { Disposable } from '../../../../../base/common/lifecycle.js';
import { waitForState } from '../../../../../base/common/observable.js';
import { isEqual } from '../../../../../base/common/resources.js';
import { InstantiationType, registerSingleton } from '../../../../../platform/instantiation/common/extensions.js';
import { createDecorator } from '../../../../../platform/instantiation/common/instantiation.js';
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

export const ICloudProjectsPagesService = createDecorator<ICloudProjectsPagesService>('cloudProjectsPagesService');

/** Shows the pages and conversations of a project in the side pane, beside the chat of its coordinator. */
export interface ICloudProjectsPagesService {
	readonly _serviceBrand: undefined;

	/**
	 * Shows a page as a tab beside the coordinator chat of `project`. The chat is left alone when showing it could send
	 * something, and when the project has no coordinator chat of its own.
	 */
	openPage(project: ICloudProject, input: EditorInput): Promise<void>;

	/** Shows a conversation: a project's own coordinator in the main area, any other one as a tab beside it. */
	openConversation(request: ICloudProjectSessionOpenRequest): Promise<void>;
}

export class CloudProjectsPagesService implements ICloudProjectsPagesService {
	declare readonly _serviceBrand: undefined;

	private _lastOpen = 0;

	constructor(
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@ISessionsService private readonly _sessionsService: ISessionsService,
		@ISessionsManagementService private readonly _sessionsManagementService: ISessionsManagementService,
		@ISessionEditorWorkingSetService private readonly _editorWorkingSetService: ISessionEditorWorkingSetService,
		@IWorkbenchLayoutService private readonly _layoutService: IWorkbenchLayoutService,
		@IEditorGroupsService private readonly _editorGroupsService: IEditorGroupsService,
		@IEditorService private readonly _editorService: IEditorService,
		@IChatWidgetService private readonly _chatWidgetService: IChatWidgetService,
	) { }

	async openPage(project: ICloudProject, input: EditorInput): Promise<void> {
		if (!await this._showCoordinatorBeside(project)) {
			input.dispose();
			return;
		}
		await this._editorService.openEditor(input, { pinned: true }, this._editorGroupsService.mainPart.activeGroup);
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

	/** Prepares the side pane. Returns `false` when something else was opened in the meantime. */
	private async _showCoordinatorBeside(project: ICloudProject): Promise<boolean> {
		const open = ++this._lastOpen;
		const sessionId = project.coordinator?.sessionId;
		const resource = sessionId ? getCloudProjectsCoordinatorResource(sessionId) : undefined;
		if (sessionId && resource
			&& !isEqual(this._sessionsService.gridHost.session.get()?.resource, resource)
			&& this._sessionsManagementService.getSession(resource)
			&& !this._cloudProjectsService.mayOpeningSend(sessionId)
		) {
			this._sessionsService.showSession(resource, { preserveFocus: true });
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

registerSingleton(ICloudProjectsPagesService, CloudProjectsPagesService, InstantiationType.Delayed);

/** Opens requested conversations, and keeps the page tabs in step with the listed projects. */
export class CloudProjectsPagesContribution extends Disposable implements IWorkbenchContribution {
	static readonly ID = 'sessions.contrib.cloudProjectsPages';

	constructor(
		@ICloudProjectsPagesService pagesService: ICloudProjectsPagesService,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IEditorService private readonly _editorService: IEditorService,
	) {
		super();
		this._register(this._cloudProjectsService.onDidRequestOpenSession(request => void pagesService.openConversation(request)));
		this._register(this._cloudProjectsService.model.onDidChange(() => this._updateTabs()));
		this._register(this._editorService.onDidEditorsChange(() => this._updateTabs()));
		this._register(this._cloudProjectsService.onDidChangeEnabled(() => {
			if (!this._cloudProjectsService.enabled) {
				void this._editorService.closeEditors(this._editorService.getEditors(EditorsOrder.SEQUENTIAL).filter(({ editor }) => editor instanceof CloudProjectPageEditorInput));
			}
		}));
		this._updateTabs();
	}

	private _updateTabs(): void {
		const pages = this._editorService.editors.filter(editor => editor instanceof CloudProjectPageEditorInput);
		const state = this._cloudProjectsService.model.state;
		const listed = state.kind === 'ready' ? [...state.projects, ...state.shared] : [];
		// The project is only named in the tabs when they would be ambiguous without it; the page itself always names it.
		const showProjectName = new Set(pages.map(page => page.project.projectId)).size > 1;
		for (const page of pages) {
			page.update(listed.find(project => project.projectId === page.project.projectId) ?? page.project, showProjectName);
		}
	}
}
