/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectChatNotice.css';
import * as dom from '../../../../../base/browser/dom.js';
import { status } from '../../../../../base/browser/ui/aria/aria.js';
import { Button } from '../../../../../base/browser/ui/button/button.js';
import { Disposable, DisposableStore, MutableDisposable, toDisposable } from '../../../../../base/common/lifecycle.js';
import { autorun, derived, IObservable, observableSignalFromEvent, observableValue } from '../../../../../base/common/observable.js';
import { isEqual } from '../../../../../base/common/resources.js';
import { localize } from '../../../../../nls.js';
import { defaultButtonStyles } from '../../../../../platform/theme/browser/defaultStyles.js';
import { EditorInput } from '../../../../../workbench/common/editor/editorInput.js';
import { ISessionsService } from '../../../../../workbench/contrib/sessions/browser/sessionsService.js';
import { ISessionsManagementService } from '../../../../../workbench/contrib/sessions/common/sessionsManagement.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { getCloudProjectsCoordinatorResource } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsChat.js';
import { ISessionEditorWorkingSetService } from '../../../layout/common/sessionEditorWorkingSet.js';
import { ICloudProjectsPagesService } from './cloudProjectsPages.js';

interface IPage {
	readonly input: EditorInput;
	readonly project: ICloudProject;
}

/**
 * Explains at the top of a page why the project's coordinator chat isn't beside it: it holds undelivered messages, which
 * showing it could send. Only the button of the notice shows the chat then.
 */
export class CloudProjectChatNotice extends Disposable {

	private readonly _page = observableValue<IPage | undefined>(this, undefined);
	private _openingChat = false;
	private readonly _content = this._register(new MutableDisposable<DisposableStore>());

	constructor(
		private readonly _parent: HTMLElement,
		private readonly _focusPage: () => void,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@ICloudProjectsPagesService private readonly _pagesService: ICloudProjectsPagesService,
		@ISessionsService private readonly _sessionsService: ISessionsService,
		@ISessionsManagementService private readonly _sessionsManagementService: ISessionsManagementService,
		@ISessionEditorWorkingSetService private readonly _editorWorkingSetService: ISessionEditorWorkingSetService,
	) {
		super();
		const page = this._withheldChatPage();
		this._register(autorun(reader => this._render(page.read(reader))));
	}

	/** The page that is shown, or `undefined` for none. */
	setPage(page: IPage | undefined): void {
		this._page.set(page, undefined);
	}

	/** The shown page while the chat of its project is held back, and `undefined` otherwise or while that isn't known yet. */
	private _withheldChatPage(): IObservable<IPage | undefined> {
		const projectsChanged = observableSignalFromEvent(this, this._cloudProjectsService.model.onDidChange);
		const sessionsChanged = observableSignalFromEvent(this, this._sessionsManagementService.onDidChangeSessions);
		const sendCheckChanged = observableSignalFromEvent(this, this._cloudProjectsService.onDidChangeSendCheck);
		return derived(this, reader => {
			const page = this._page.read(reader);
			if (!page) {
				return undefined;
			}
			projectsChanged.read(reader);
			sessionsChanged.read(reader);
			sendCheckChanged.read(reader);
			// The chat may be about to be shown while the window or the tabs of a chat are being restored.
			if (!this._sessionsService.initialRestoreComplete.read(reader) || this._editorWorkingSetService.restoreState.read(reader).restoring) {
				return undefined;
			}
			const sessionId = this._currentProject(page).coordinator?.sessionId;
			const resource = sessionId ? getCloudProjectsCoordinatorResource(sessionId) : undefined;
			const withheld = sessionId && resource
				&& !isEqual(this._sessionsService.gridHost.session.read(reader)?.resource, resource)
				&& this._sessionsManagementService.getSession(resource)
				&& this._cloudProjectsService.wouldOpeningSend(sessionId);
			return withheld ? page : undefined;
		});
	}

	/** The project as it was last listed: it may have got its coordinator after the page was opened. */
	private _currentProject({ project }: IPage): ICloudProject {
		const state = this._cloudProjectsService.model.state;
		return (state.kind === 'ready' ? state.projects.find(candidate => candidate.projectId === project.projectId) : undefined) ?? project;
	}

	private async _openChat(page: IPage): Promise<void> {
		// The chat takes the focus, so the page must not when the notice goes away.
		this._openingChat = true;
		try {
			await this._pagesService.openChatBeside(this._currentProject(page), page.input);
		} finally {
			this._openingChat = false;
		}
	}

	private _render(page: IPage | undefined): void {
		this._content.clear();
		if (!page) {
			return;
		}
		const store = this._content.value = new DisposableStore();
		const message = localize('cloudProjects.chatNotice.message', "This project's chat isn't open because it has messages that may not have been delivered. Opening it may send them.");
		const element = dom.$('.cloud-project-chat-notice');
		element.setAttribute('role', 'group');
		element.setAttribute('aria-label', message);
		// Runs before the button is disposed, which would take the focus with it.
		store.add(toDisposable(() => {
			const hadFocus = dom.isAncestorOfActiveElement(element);
			element.remove();
			if (hadFocus && this._page.get() && !this._openingChat) {
				this._focusPage();
			}
		}));
		dom.append(element, dom.$('.message')).textContent = message;
		const button = store.add(new Button(element, { ...defaultButtonStyles, secondary: true }));
		button.label = localize('cloudProjects.chatNotice.open', "Open Chat");
		store.add(button.onDidClick(() => void this._openChat(page)));
		this._parent.prepend(element);
		status(message);
	}
}
