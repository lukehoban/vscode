/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Codicon } from '../../../../../../base/common/codicons.js';
import { Event } from '../../../../../../base/common/event.js';
import { URI } from '../../../../../../base/common/uri.js';
import { localize } from '../../../../../../nls.js';
import { ISession, ISessionEnvironment, ISessionType, ISessionWorkspace, ISessionWorkspaceBrowseAction } from '../../../../../services/sessions/common/session.js';
import { IChatMovedEvent, ISessionChangeEvent, ISessionsProvider } from '../../../common/sessionsProvider.js';

export const CLOUD_PROJECTS_SESSIONS_PROVIDER_ID = 'default-cloud-projects';

function unsupported(): never {
	throw new Error(localize('cloudProjects.provider.unsupported', "This operation is not available for Cloud Projects."));
}

/**
 * The sessions provider of Cloud Projects. It is registered only while Cloud Projects is turned on.
 *
 * Projects are not sessions: they appear in the dedicated project tree, which reads them through
 * `ICloudProjectsService`. This provider is the seam through which a project's coordinator and worker
 * sessions join the shared sessions catalog and its chat surface. It lists no sessions of its own yet, and
 * it never creates or resumes work: listing and opening only read.
 *
 * Extension point: the coordinator chat contribution supplies the session catalog by implementing
 * {@link getSessions}, {@link getSession} and {@link onDidChangeSessions}.
 */
export class CloudProjectsSessionsProvider implements ISessionsProvider {

	readonly id = CLOUD_PROJECTS_SESSIONS_PROVIDER_ID;
	readonly label = localize('cloudProjects.provider.label', "Cloud Projects");
	readonly environment: ISessionEnvironment = { id: 'cloud-projects', label: this.label };
	readonly icon = Codicon.project;
	// Orders after the other providers, so Cloud Projects never changes which one is the default.
	readonly order = 100;

	readonly sessionTypes: readonly ISessionType[] = [];
	readonly onDidChangeSessionTypes = Event.None;
	readonly onDidChangeSessions: Event<ISessionChangeEvent> = Event.None;
	readonly onDidMoveChat: Event<IChatMovedEvent> = Event.None;
	readonly onDidChangeModels = Event.None;
	readonly browseActions: readonly ISessionWorkspaceBrowseAction[] = [];

	getSessions(): ISession[] {
		return [];
	}

	getSession(_resource: URI): ISession | undefined {
		return undefined;
	}

	canMoveChat(): boolean {
		return false;
	}

	canMoveSessionUnder(): boolean {
		return false;
	}

	resolveWorkspace(_workspaceUri: URI): ISessionWorkspace | undefined {
		return undefined;
	}

	getSessionTypes(): ISessionType[] {
		return [];
	}

	moveChat = unsupported;
	moveSessionUnder = unsupported;
	createNewSession = unsupported;
	createQuickChat = unsupported;
	getModelsSnapshot = unsupported;
	getModelPickerOptions = unsupported;
	createNewChat = unsupported;
	getNestedChatWorkspaceSupport = unsupported;
	resolveNestedChatFolder = unsupported;
	getNestedChatBranches = unsupported;
	applyNestedChatWorkspace = unsupported;
	forkChat = unsupported;
	createSideChat = unsupported;
	sendRequest = unsupported;
	renameChat = unsupported;
	renameSession = unsupported;
	setModel = unsupported;
	archiveSession = unsupported;
	unarchiveSession = unsupported;
	setSessionReadState = unsupported;
	deleteSession = unsupported;
	deleteSessions = unsupported;
	deleteChat = unsupported;

	deleteNewSession(_sessionId: string): void {
		// Drafts are never created, so there is nothing to delete.
	}
}
