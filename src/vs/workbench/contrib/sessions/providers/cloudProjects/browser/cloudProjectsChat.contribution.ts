/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CancellationToken } from '../../../../../../base/common/cancellation.js';
import { Codicon } from '../../../../../../base/common/codicons.js';
import { Disposable, DisposableStore, MutableDisposable } from '../../../../../../base/common/lifecycle.js';
import { ResourceMap } from '../../../../../../base/common/map.js';
import { URI } from '../../../../../../base/common/uri.js';
import { localize } from '../../../../../../nls.js';
import { IConfigurationService } from '../../../../../../platform/configuration/common/configuration.js';
import { ExtensionIdentifier } from '../../../../../../platform/extensions/common/extensions.js';
import { IInstantiationService } from '../../../../../../platform/instantiation/common/instantiation.js';
import { ILogService } from '../../../../../../platform/log/common/log.js';
import { IQuickInputService, IQuickPickItem } from '../../../../../../platform/quickinput/common/quickInput.js';
import { IStorageService, StorageScope, StorageTarget } from '../../../../../../platform/storage/common/storage.js';
import { IAuthenticationService } from '../../../../../services/authentication/common/authentication.js';
import { IDefaultAccountService } from '../../../../../../platform/defaultAccount/common/defaultAccount.js';
import { IWorkbenchContribution, registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../common/contributions.js';
import { IChatSession, IChatSessionsService } from '../../../../chat/common/chatSessionsService.js';
import { ChatAgentLocation, ChatModeKind } from '../../../../chat/common/constants.js';
import { IChatAgentData, IChatAgentService } from '../../../../chat/common/participants/chatAgents.js';
import { CLOUD_PROJECTS_ENABLED_SETTING, CLOUD_PROJECTS_USE_MOCK_SETTING } from '../../../common/cloudProjectsConstants.js';
import { CloudProjectsApiClient, createCloudProjectsAccessTokenProvider } from '../common/cloudProjectsApi.js';
import { ICloudProjectRecovery, CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, parseCloudProjectsCoordinatorResource } from '../common/cloudProjectsChat.js';
import { CloudProjectsChatClient, CloudProjectsRecoveryAction, ICloudProjectsChatBackend } from '../common/cloudProjectsChatApi.js';
import { CloudProjectsMockChatBackend } from '../common/cloudProjectsChatMock.js';
import { CloudProjectsOutbox, ICloudProjectsOutboxEntry, ICloudProjectsOutboxStorage } from '../common/cloudProjectsOutbox.js';
import { CloudProjectsCoordinatorChatSession } from './cloudProjectsChatSession.js';
import { ICloudProjectsService } from './cloudProjectsService.js';

const outboxStorageKey = 'cloudProjects.outbox';

/**
 * Presents project coordinator conversations in the chat surface. Inert unless
 * Cloud Projects is enabled; reading a conversation never starts a sandbox.
 */
class CloudProjectsChatContribution extends Disposable implements IWorkbenchContribution {

	static readonly ID = 'workbench.contrib.cloudProjectsChat';

	private readonly _registration = this._register(new MutableDisposable<DisposableStore>());
	private readonly _sessions = new ResourceMap<CloudProjectsCoordinatorChatSession>();

	constructor(
		@IConfigurationService private readonly _configurationService: IConfigurationService,
		@IChatSessionsService private readonly _chatSessionsService: IChatSessionsService,
		@IChatAgentService private readonly _chatAgentService: IChatAgentService,
		@IAuthenticationService private readonly _authenticationService: IAuthenticationService,
		@IDefaultAccountService private readonly _defaultAccountService: IDefaultAccountService,
		@IQuickInputService private readonly _quickInputService: IQuickInputService,
		@IStorageService private readonly _storageService: IStorageService,
		@ILogService private readonly _logService: ILogService,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IInstantiationService _instantiationService: IInstantiationService,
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

		const backend: ICloudProjectsChatBackend = this._configurationService.getValue<boolean>(CLOUD_PROJECTS_USE_MOCK_SETTING)
			? new CloudProjectsMockChatBackend()
			: new CloudProjectsChatClient(new CloudProjectsApiClient(createCloudProjectsAccessTokenProvider(this._authenticationService, this._defaultAccountService)));
		const outbox = store.add(new CloudProjectsOutbox(backend, this._createOutboxStorage()));

		store.add(this._chatSessionsService.registerChatSessionContribution({
			type: CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE,
			name: CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE,
			displayName: localize('cloudProjects.chat.displayName', "Project Coordinator"),
			description: localize('cloudProjects.chat.description', "Chat with a project's coordinator."),
			hideFromSessionTypePicker: true,
			icon: '$(organization)',
			canDelegate: false,
			supportsDelegation: false,
		}));

		store.add(this._chatSessionsService.registerChatSessionContentProvider(CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, {
			provideChatSessionContent: async (sessionResource: URI): Promise<IChatSession> => {
				const sessionId = parseCloudProjectsCoordinatorResource(sessionResource);
				if (!sessionId) {
					throw new Error(`Not a coordinator conversation: ${sessionResource.toString()}`);
				}
				this._sessions.get(sessionResource)?.dispose();
				const session = new CloudProjectsCoordinatorChatSession({
					sessionResource,
					sessionId,
					participant: CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE,
					backend,
					outbox,
					getCoordinatorInfo: () => this._cloudProjectsService.model.getCoordinatorInfo(sessionId),
					pickRecovery: recovery => this._pickRecovery(recovery),
					logService: this._logService,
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
			id: CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE,
			name: CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE,
			fullName: localize('cloudProjects.chat.displayName', "Project Coordinator"),
			description: localize('cloudProjects.chat.description', "Chat with a project's coordinator."),
			extensionId: new ExtensionIdentifier('vscode.cloud-projects'),
			extensionVersion: undefined,
			extensionPublisherId: 'vscode',
			extensionDisplayName: localize('cloudProjects.chat.displayName', "Project Coordinator"),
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
					return { errorDetails: { message: localize('cloudProjects.chat.noSession', "This conversation is not open."), isExpectedError: true } };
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

	private async _pickRecovery(recovery: ICloudProjectRecovery): Promise<CloudProjectsRecoveryAction | undefined> {
		const items: (IQuickPickItem & { action: CloudProjectsRecoveryAction })[] = [];
		if (recovery.canReconnect) {
			items.push({ action: 'reconnect', label: localize('cloudProjects.recover.reconnect', "Reconnect"), detail: localize('cloudProjects.recover.reconnect.detail', "Keeps the current sandbox and everything in it.") });
		}
		if (recovery.canStartFresh) {
			items.push({ action: 'fresh', label: localize('cloudProjects.recover.fresh', "Start Fresh"), detail: localize('cloudProjects.recover.fresh.detail', "Uses a new sandbox. The coordinator forgets the earlier conversation.") });
		}
		if (recovery.canReplace) {
			items.push({ action: 'replacement', label: localize('cloudProjects.recover.replace', "Replace Coordinator"), detail: localize('cloudProjects.recover.replace.detail', "Uses a new sandbox with a limited handoff. Work that was not pushed is lost.") });
		}
		const picked = await this._quickInputService.pick(items, { placeHolder: localize('cloudProjects.recover.placeholder', "Choose how to recover the coordinator") });
		return picked?.action;
	}
}

registerWorkbenchContribution2(CloudProjectsChatContribution.ID, CloudProjectsChatContribution, WorkbenchPhase.AfterRestored);
