/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { IChatWidgetService } from '../../../../chat/browser/chat.js';
import { createCloudProjectsTabVisibility } from './cloudProjectsChatTabVisibility.js';
import { CancellationToken } from '../../../../../../base/common/cancellation.js';
import { Codicon } from '../../../../../../base/common/codicons.js';
import { Disposable, DisposableStore, MutableDisposable } from '../../../../../../base/common/lifecycle.js';
import { ResourceMap } from '../../../../../../base/common/map.js';
import { URI } from '../../../../../../base/common/uri.js';
import { localize } from '../../../../../../nls.js';
import { IConfigurationService } from '../../../../../../platform/configuration/common/configuration.js';
import { ExtensionIdentifier } from '../../../../../../platform/extensions/common/extensions.js';
import { ILogService } from '../../../../../../platform/log/common/log.js';
import { IStorageService, StorageScope, StorageTarget } from '../../../../../../platform/storage/common/storage.js';
import { IAuthenticationService } from '../../../../../services/authentication/common/authentication.js';
import { IDefaultAccountService } from '../../../../../../platform/defaultAccount/common/defaultAccount.js';
import { IWorkbenchContribution, registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../common/contributions.js';
import { IEditorService } from '../../../../../services/editor/common/editorService.js';
import { closeCloudProjectsChatEditors } from './cloudProjectsChatEditors.js';
import { IChatSession, IChatSessionsService } from '../../../../chat/common/chatSessionsService.js';
import { ChatAgentLocation, ChatModeKind } from '../../../../chat/common/constants.js';
import { IChatAgentData, IChatAgentService } from '../../../../chat/common/participants/chatAgents.js';
import { CLOUD_PROJECTS_ENABLED_SETTING, CLOUD_PROJECTS_USE_MOCK_SETTING } from '../../../common/cloudProjectsConstants.js';
import { CloudProjectsApiClient, createCloudProjectsAccessTokenProvider } from '../common/cloudProjectsApi.js';
import { CloudProjectsApiError } from '../common/cloudProjectsApiError.js';
import { CloudProjectsOutbox, ICloudProjectsOutboxEntry, ICloudProjectsOutboxStorage } from '../common/cloudProjectsOutbox.js';
import { CLOUD_PROJECTS_SHARED_BUSY_POLL_MS, CLOUD_PROJECTS_SHARED_IDLE_POLL_MS, CLOUD_PROJECTS_SHARED_SESSION_TYPE, CloudProjectsMockSharedClient, CloudProjectsSharedChatBackend, CloudProjectsSharedClient, parseCloudProjectsSharedResource } from '../common/cloudProjectsShared.js';
import { CloudProjectsCoordinatorChatSession } from './cloudProjectsChatSession.js';
import { ICloudProjectsRequestService } from '../common/cloudProjectsRequestService.js';
import { ICloudProjectsService } from './cloudProjectsService.js';

const outboxStorageKey = 'cloudProjects.sharedOutbox';

/**
 * Presents the conversation of a project shared with the user in the chat surface. It reuses the
 * coordinator conversation's session, so reading, polling and the unknown-outcome handling of a
 * message are the same. Inert unless Cloud Projects is enabled; reading never starts a sandbox.
 */
class CloudProjectsSharedChatContribution extends Disposable implements IWorkbenchContribution {

	static readonly ID = 'workbench.contrib.cloudProjectsSharedChat';

	private readonly _registration = this._register(new MutableDisposable<DisposableStore>());
	private readonly _sessions = new ResourceMap<CloudProjectsCoordinatorChatSession>();

	constructor(
		@IConfigurationService private readonly _configurationService: IConfigurationService,
		@IChatSessionsService private readonly _chatSessionsService: IChatSessionsService,
		@IChatAgentService private readonly _chatAgentService: IChatAgentService,
		@IAuthenticationService private readonly _authenticationService: IAuthenticationService,
		@IDefaultAccountService private readonly _defaultAccountService: IDefaultAccountService,
		@IStorageService private readonly _storageService: IStorageService,
		@ILogService private readonly _logService: ILogService,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@ICloudProjectsRequestService private readonly _requestService: ICloudProjectsRequestService,
		@IEditorService private readonly _editorService: IEditorService,
		@IChatWidgetService private readonly _chatWidgetService: IChatWidgetService,
	) {
		super();
		this._update();
		this._register(this._configurationService.onDidChangeConfiguration(e => {
			if (e.affectsConfiguration(CLOUD_PROJECTS_ENABLED_SETTING) || e.affectsConfiguration(CLOUD_PROJECTS_USE_MOCK_SETTING)) {
				this._update();
			}
		}));
	}

	private _update(): void {
		this._registration.clear();
		if (!this._configurationService.getValue<boolean>(CLOUD_PROJECTS_ENABLED_SETTING)) {
			return;
		}
		const store = new DisposableStore();
		this._registration.value = store;

		const client = this._configurationService.getValue<boolean>(CLOUD_PROJECTS_USE_MOCK_SETTING)
			? new CloudProjectsMockSharedClient()
			: new CloudProjectsSharedClient(new CloudProjectsApiClient(createCloudProjectsAccessTokenProvider(this._authenticationService, this._defaultAccountService), this._requestService.fetch, undefined, this._logService));
		const backend = new CloudProjectsSharedChatBackend(client);
		const outbox = store.add(new CloudProjectsOutbox(backend, this._createOutboxStorage()));

		store.add(this._chatSessionsService.registerChatSessionContribution({
			type: CLOUD_PROJECTS_SHARED_SESSION_TYPE,
			name: CLOUD_PROJECTS_SHARED_SESSION_TYPE,
			displayName: localize('cloudProjects.shared.displayName', "Shared Project"),
			description: localize('cloudProjects.shared.description', "Chat in a project shared with you."),
			hideFromSessionTypePicker: true,
			icon: '$(organization)',
			canDelegate: false,
			supportsDelegation: false,
			// The service picks the model, so sending must not depend on models being available in VS Code.
			supportsAutoModel: true,
		}));

		store.add(this._chatSessionsService.registerChatSessionContentProvider(CLOUD_PROJECTS_SHARED_SESSION_TYPE, {
			provideChatSessionContent: async (sessionResource: URI): Promise<IChatSession> => {
				const projectId = parseCloudProjectsSharedResource(sessionResource);
				if (!projectId) {
					throw new Error(`Not a shared project conversation: ${sessionResource.toString()}`);
				}
				this._sessions.get(sessionResource)?.dispose();
				const session = new CloudProjectsCoordinatorChatSession({
					sessionResource,
					sessionId: projectId,
					participant: CLOUD_PROJECTS_SHARED_SESSION_TYPE,
					backend,
					outbox,
					getCoordinatorInfo: () => {
						const project = this._cloudProjectsService.model.getSharedProject(projectId);
						return project ? { hold: project.coordinator?.hold, projectStopped: project.status === 'stopped' } : undefined;
					},
					checkProjectGone: async () => {
						// Only a refused read of this exact project says it isn't shared anymore; any other failure says nothing.
						try {
							return await client.getProject(projectId) ? undefined : 'notShared';
						} catch (error) {
							return error instanceof CloudProjectsApiError && (error.code === 'not_authorized' || error.status === 403 || error.status === 404 || error.status === 410) ? 'notShared' : undefined;
						}
					},
					close: () => void closeCloudProjectsChatEditors(this._editorService, sessionResource),
					pickRecovery: async () => undefined,
					logService: this._logService,
					pollIntervalsMs: { active: CLOUD_PROJECTS_SHARED_BUSY_POLL_MS, idle: CLOUD_PROJECTS_SHARED_IDLE_POLL_MS },
					tabVisibility: createCloudProjectsTabVisibility(this._chatWidgetService, sessionResource),
				});
				this._sessions.set(sessionResource, session);
				session.onWillDispose(() => {
					if (this._sessions.get(sessionResource) === session) {
						this._sessions.delete(sessionResource);
					}
				});
				await session.load();
				return session;
			},
		}));

		const agentData: IChatAgentData = {
			id: CLOUD_PROJECTS_SHARED_SESSION_TYPE,
			name: CLOUD_PROJECTS_SHARED_SESSION_TYPE,
			fullName: localize('cloudProjects.shared.displayName', "Shared Project"),
			description: localize('cloudProjects.shared.description', "Chat in a project shared with you."),
			extensionId: new ExtensionIdentifier('vscode.cloud-projects'),
			extensionVersion: undefined,
			extensionPublisherId: 'vscode',
			extensionDisplayName: localize('cloudProjects.shared.displayName', "Shared Project"),
			isDefault: false,
			isDynamic: true,
			isCore: true,
			metadata: { themeIcon: Codicon.organization },
			slashCommands: [],
			locations: [ChatAgentLocation.Chat],
			modes: [ChatModeKind.Agent, ChatModeKind.Ask],
			disambiguation: [],
		};
		store.add(this._chatAgentService.registerDynamicAgent(agentData, {
			invoke: async (request, progress, _history, token: CancellationToken) => {
				const session = this._sessions.get(request.sessionResource);
				if (!session) {
					return { errorDetails: { message: localize('cloudProjects.shared.noSession', "This conversation is not open."), isExpectedError: true } };
				}
				return session.send(request, parts => progress(parts), token);
			},
		}));
		store.add({ dispose: () => { for (const session of this._sessions.values()) { session.dispose(); } this._sessions.clear(); } });
	}

	private _createOutboxStorage(): ICloudProjectsOutboxStorage {
		return {
			load: () => {
				try {
					const stored = JSON.parse(this._storageService.get(outboxStorageKey, StorageScope.PROFILE, '[]'));
					return Array.isArray(stored) ? stored as ICloudProjectsOutboxEntry[] : [];
				} catch {
					return [];
				}
			},
			save: entries => this._storageService.store(outboxStorageKey, JSON.stringify(entries), StorageScope.PROFILE, StorageTarget.MACHINE),
		};
	}
}

registerWorkbenchContribution2(CloudProjectsSharedChatContribution.ID, CloudProjectsSharedChatContribution, WorkbenchPhase.AfterRestored);
