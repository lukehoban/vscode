/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Codicon } from '../../../../../../base/common/codicons.js';
import { Emitter, Event } from '../../../../../../base/common/event.js';
import { constObservable, IReader, observableValue } from '../../../../../../base/common/observable.js';
import { URI } from '../../../../../../base/common/uri.js';
import { localize } from '../../../../../../nls.js';
import { getSessionApplication } from '../../../../../services/sessions/common/sessionApplication.js';
import { ChatInteractivity, IChat, ISession, ISessionEnvironment, ISessionType, ISessionWorkspace, ISessionWorkspaceBrowseAction, SessionStatus, toSessionId } from '../../../../../services/sessions/common/session.js';
import { CLOUD_PROJECTS_SESSIONS_PROVIDER_ID } from '../../../common/cloudProjectsConstants.js';
import { IChatMovedEvent, ISessionChangeEvent, ISessionModelPickerOptions, ISessionModelsSnapshot, ISessionsProvider } from '../../../common/sessionsProvider.js';
import { ICloudProject } from '../common/cloudProjects.js';
import { cloudProjectCodicon } from '../common/cloudProjectsAppearance.js';
import { CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, getCloudProjectsCoordinatorResource } from '../common/cloudProjectsChat.js';
import { CloudProjectsModel } from '../common/cloudProjectsModel.js';

const PROVIDER_LABEL = localize('cloudProjects.provider.label', "Cloud Projects");

interface IPublishedCoordinatorSession {
	readonly session: ISession;
	update(project: ICloudProject): boolean;
	setReadState(isRead: boolean): boolean;
}

/** The later of the coordinator's last activity and the last change of the project, whose time a conversation does not move. */
function getLastActivity(project: ICloudProject): Date {
	const activity = Date.parse(project.coordinator?.lastActivityAt ?? '');
	const updated = Date.parse(project.updatedAt);
	return new Date(Number.isNaN(activity) ? updated : Number.isNaN(updated) ? activity : Math.max(activity, updated));
}

function createCoordinatorSession(project: ICloudProject, coordinatorSessionId: string): IPublishedCoordinatorSession {
	const resource = getCloudProjectsCoordinatorResource(coordinatorSessionId);
	const owner = {};
	// The list can only show a codicon, so this is the closest one.
	let icon = cloudProjectCodicon(project.icon);
	const title = observableValue(owner, project.name);
	const updatedAt = observableValue(owner, getLastActivity(project));
	const status = constObservable(SessionStatus.Completed);
	const workspace = constObservable(undefined);
	// The service reports no read state, so a conversation is never shown as unread without a reason.
	const isReadObservable = observableValue(owner, true);
	const isArchived = constObservable(false);
	const modelId = constObservable(undefined);
	const mode = constObservable(undefined);
	const description = constObservable(undefined);
	const lastTurnEnd = constObservable(undefined);
	const chat: IChat = {
		resource,
		createdAt: new Date(project.createdAt),
		title,
		updatedAt,
		status,
		workspace,
		isRead: isReadObservable,
		isArchived,
		modelId,
		modelSource: constObservable(undefined),
		mode,
		description,
		lastTurnEnd,
		changes: constObservable([]),
		changesets: constObservable(undefined),
		checkpoints: constObservable(undefined),
		interactivity: constObservable(ChatInteractivity.Full),
		capabilities: constObservable({ canRename: false, canArchive: false, canDelete: false }),
	};
	const session: ISession = {
		sessionId: toSessionId(CLOUD_PROJECTS_SESSIONS_PROVIDER_ID, resource),
		resource,
		providerId: CLOUD_PROJECTS_SESSIONS_PROVIDER_ID,
		sessionType: CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE,
		harness: 'copilot',
		environment: 'cloud-projects',
		application: constObservable(getSessionApplication('vscode')),
		get icon() { return icon; },
		createdAt: new Date(project.createdAt),
		workspace,
		groupLabel: PROVIDER_LABEL,
		title,
		updatedAt,
		status,
		modelId,
		mode,
		loading: constObservable(false),
		isArchived,
		isRead: isReadObservable,
		description,
		lastTurnEnd,
		chats: constObservable([chat]),
		mainChat: constObservable(chat),
		capabilities: constObservable({ supportsMultipleChats: false }),
	};
	let signature = JSON.stringify(project);
	let read = true;
	return {
		session,
		update(nextProject) {
			const nextSignature = JSON.stringify(nextProject);
			if (nextSignature === signature) {
				return false;
			}
			signature = nextSignature;
			icon = cloudProjectCodicon(nextProject.icon);
			title.set(nextProject.name, undefined);
			updatedAt.set(getLastActivity(nextProject), undefined);
			return true;
		},
		setReadState(isRead) {
			if (read === isRead) {
				return false;
			}
			read = isRead;
			isReadObservable.set(isRead, undefined);
			return true;
		},
	};
}

function unsupported(): never {
	throw new Error(localize('cloudProjects.provider.unsupported', "This operation is not available for Cloud Projects."));
}

/**
 * The sessions provider of Cloud Projects. It is registered only while Cloud Projects is turned on.
 *
 * Projects are not sessions: they appear in the dedicated project tree, which reads them through
 * `ICloudProjectsService`. This provider publishes each project's coordinator to the shared sessions catalog
 * and chat surface. Listing and opening only read.
 */
export class CloudProjectsSessionsProvider implements ISessionsProvider {

	readonly id = CLOUD_PROJECTS_SESSIONS_PROVIDER_ID;
	readonly label = PROVIDER_LABEL;
	readonly environment: ISessionEnvironment = { id: 'cloud-projects', label: this.label };
	readonly icon = Codicon.project;
	// Orders after the other providers, so Cloud Projects never changes which one is the default.
	readonly order = 100;

	readonly sessionTypes: readonly ISessionType[] = [];
	readonly onDidChangeSessionTypes = Event.None;
	private readonly _onDidChangeSessions = new Emitter<ISessionChangeEvent>();
	readonly onDidChangeSessions = this._onDidChangeSessions.event;
	readonly onDidMoveChat: Event<IChatMovedEvent> = Event.None;
	readonly onDidChangeModels = Event.None;
	readonly browseActions: readonly ISessionWorkspaceBrowseAction[] = [];
	private readonly _sessions = new Map<string, IPublishedCoordinatorSession>();
	private readonly _modelListener: { dispose(): void };

	constructor(private readonly model: CloudProjectsModel) {
		this._refreshSessions();
		this._modelListener = this.model.onDidChange(this._refreshSessions, this);
	}

	dispose(): void {
		this._modelListener.dispose();
		this._onDidChangeSessions.dispose();
	}

	getSessions(): ISession[] {
		return [...this._sessions.values()].map(entry => entry.session);
	}

	getSession(resource: URI): ISession | undefined {
		return this._sessions.get(resource.toString())?.session;
	}

	// The Sessions model picker is only rendered in the new-chat composers, which a coordinator never appears in, and it stays hidden
	// for an empty catalog with Auto offered. A coordinator chat has its own model and reasoning-effort picker, driven by the chat
	// session's options, so this provider reports no models and ignores writes rather than showing a second, inaccurate picker.
	getModelsSnapshot(): ISessionModelsSnapshot {
		return { models: [], desiredModelResolution: { kind: 'notRequested' }, modelTarget: undefined };
	}

	getModelPickerOptions(): ISessionModelPickerOptions {
		return { showUnavailableFeatured: false, showManageModelsAction: false, showAutoModel: true };
	}

	setModel(): void {
		// The service picks the model.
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
	createNewChat = unsupported;
	getNestedChatWorkspaceSupport(_sessionId: string, _chat: URI, _reader: IReader | undefined): undefined {
		return undefined;
	}
	resolveNestedChatFolder = unsupported;
	getNestedChatBranches = unsupported;
	applyNestedChatWorkspace = unsupported;
	forkChat = unsupported;
	createSideChat = unsupported;
	sendRequest = unsupported;
	renameChat = unsupported;
	renameSession = unsupported;
	archiveSession = unsupported;
	unarchiveSession = unsupported;
	deleteSession = unsupported;
	deleteSessions = unsupported;
	deleteChat = unsupported;

	async setSessionReadState(sessionId: string, isRead: boolean): Promise<void> {
		const entry = [...this._sessions.values()].find(candidate => candidate.session.sessionId === sessionId);
		if (!entry) {
			throw new Error(localize('cloudProjects.provider.sessionNotFound', "The Cloud Projects conversation could not be found."));
		}
		if (entry.setReadState(isRead)) {
			this._onDidChangeSessions.fire({ added: [], removed: [], changed: [entry.session] });
		}
	}

	deleteNewSession(_sessionId: string): void {
		// Drafts are never created, so there is nothing to delete.
	}

	private readonly _refreshSessions = (): void => {
		const state = this.model.state;
		// A refresh in progress or a failed one keeps what the person already has; losing the sign-in or access clears it.
		if (state.kind === 'loading' || state.kind === 'error') {
			return;
		}
		const next = new Map<string, IPublishedCoordinatorSession>();
		const added: ISession[] = [];
		const changed: ISession[] = [];
		// Shared projects have no coordinator session of their own; they open in the shared view.
		for (const project of state.kind === 'ready' ? state.projects : []) {
			const coordinatorSessionId = project.coordinator?.sessionId;
			if (project.orchestrator || !coordinatorSessionId) {
				continue;
			}
			const resource = getCloudProjectsCoordinatorResource(coordinatorSessionId);
			const key = resource.toString();
			const existing = this._sessions.get(key);
			if (existing) {
				if (existing.update(project)) {
					changed.push(existing.session);
				}
				next.set(key, existing);
			} else {
				const entry = createCoordinatorSession(project, coordinatorSessionId);
				next.set(key, entry);
				added.push(entry.session);
			}
		}
		const removed = [...this._sessions.entries()]
			.filter(([key]) => !next.has(key))
			.map(([, entry]) => entry.session);
		this._sessions.clear();
		for (const [key, entry] of next) {
			this._sessions.set(key, entry);
		}
		if (added.length || removed.length || changed.length) {
			this._onDidChangeSessions.fire({ added, removed, changed });
		}
	};
}
