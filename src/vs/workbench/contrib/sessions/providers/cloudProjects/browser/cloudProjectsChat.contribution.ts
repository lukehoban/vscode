/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CancellationToken } from '../../../../../../base/common/cancellation.js';
import { Codicon } from '../../../../../../base/common/codicons.js';
import { Disposable, DisposableStore, MutableDisposable, toDisposable } from '../../../../../../base/common/lifecycle.js';
import { ResourceMap } from '../../../../../../base/common/map.js';
import { URI } from '../../../../../../base/common/uri.js';
import { localize } from '../../../../../../nls.js';
import { IConfigurationService } from '../../../../../../platform/configuration/common/configuration.js';
import { ExtensionIdentifier } from '../../../../../../platform/extensions/common/extensions.js';
import { IInstantiationService } from '../../../../../../platform/instantiation/common/instantiation.js';
import { ILogService } from '../../../../../../platform/log/common/log.js';
import { IDialogService } from '../../../../../../platform/dialogs/common/dialogs.js';
import { INotificationService, Severity } from '../../../../../../platform/notification/common/notification.js';
import { IQuickInputService, IQuickPickItem } from '../../../../../../platform/quickinput/common/quickInput.js';
import { IStorageService, StorageScope, StorageTarget } from '../../../../../../platform/storage/common/storage.js';
import { IAuthenticationService } from '../../../../../services/authentication/common/authentication.js';
import { IDefaultAccountService } from '../../../../../../platform/defaultAccount/common/defaultAccount.js';
import { IWorkbenchContribution, registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../common/contributions.js';
import { IChatSession, IChatSessionProviderOptionItem, IChatSessionsService } from '../../../../chat/common/chatSessionsService.js';
import { ChatAgentLocation, ChatModeKind } from '../../../../chat/common/constants.js';
import { IChatAgentData, IChatAgentService } from '../../../../chat/common/participants/chatAgents.js';
import { CLOUD_PROJECTS_ENABLED_SETTING, CLOUD_PROJECTS_USE_MOCK_SETTING } from '../../../common/cloudProjectsConstants.js';
import { CloudProjectsApiClient, createCloudProjectsAccessTokenProvider } from '../common/cloudProjectsApi.js';
import { ICloudProjectRecovery, CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, parseCloudProjectsCoordinatorResource } from '../common/cloudProjectsChat.js';
import { CloudProjectsChatClient, ICloudProjectsModel, CloudProjectsRecoveryAction, ICloudProjectsChatBackend } from '../common/cloudProjectsChatApi.js';
import { CloudProjectsMockChatBackend } from '../common/cloudProjectsChatMock.js';
import { CloudProjectsOutbox, ICloudProjectsOutboxEntry, ICloudProjectsOutboxStorage } from '../common/cloudProjectsOutbox.js';
import { CloudProjectsCoordinatorChatSession } from './cloudProjectsChatSession.js';
import { ICloudProjectsService } from './cloudProjectsService.js';

const MODEL_OPTION_GROUP_ID = 'model';
const outboxStorageKey = 'cloudProjects.outbox';

/**
 * Presents project coordinator conversations in the chat surface. Inert unless
 * Cloud Projects is enabled; reading a conversation never starts a sandbox.
 */
class CloudProjectsChatContribution extends Disposable implements IWorkbenchContribution {

	static readonly ID = 'workbench.contrib.cloudProjectsChat';

	private readonly _registration = this._register(new MutableDisposable<DisposableStore>());
	private readonly _sessions = new ResourceMap<CloudProjectsCoordinatorChatSession>();
	/** The model each open conversation last accepted, to restore the picker when a change is refused. */
	private readonly _acceptedModels = new ResourceMap<string>();
	private _models: Promise<readonly ICloudProjectsModel[]> | undefined;
	private _isRevertingModel = false;

	constructor(
		@IConfigurationService private readonly _configurationService: IConfigurationService,
		@IChatSessionsService private readonly _chatSessionsService: IChatSessionsService,
		@IChatAgentService private readonly _chatAgentService: IChatAgentService,
		@IAuthenticationService private readonly _authenticationService: IAuthenticationService,
		@IDefaultAccountService private readonly _defaultAccountService: IDefaultAccountService,
		@IQuickInputService private readonly _quickInputService: IQuickInputService,
		@IDialogService private readonly _dialogService: IDialogService,
		@INotificationService private readonly _notificationService: INotificationService,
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

		this._models = undefined;
		store.add(toDisposable(() => this._chatSessionsService.setOptionGroupsForSessionType(CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, 0, undefined)));
		store.add(this._chatSessionsService.onDidChangeSessionOptions(e => {
			const value = e.updates.get(MODEL_OPTION_GROUP_ID);
			const session = this._sessions.get(e.sessionResource);
			if (session && value && !this._isRevertingModel) {
				void this._applyModel(session, typeof value === 'string' ? value : value.id);
			}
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
					this._acceptedModels.delete(sessionResource);
					if (this._sessions.get(sessionResource) === session) {
						this._sessions.delete(sessionResource);
					}
				});
				await session.load();
				void this._publishModels(backend);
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

	/** Reads the model catalog the first time a conversation opens, never at startup; a failed read is tried again on the next open. */
	private async _publishModels(backend: ICloudProjectsChatBackend): Promise<void> {
		const request = this._models ??= backend.listModels();
		try {
			const models = await request;
			if (!models.length || this._models !== request) {
				return;
			}
			const items: IChatSessionProviderOptionItem[] = models.map(model => ({ id: model.id, name: model.name, description: model.description }));
			this._chatSessionsService.setOptionGroupsForSessionType(CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, 0, [{
				id: MODEL_OPTION_GROUP_ID,
				name: localize('cloudProjects.chat.model', "Model"),
				description: localize('cloudProjects.chat.model.description', "The model the coordinator uses for its next turns."),
				items,
			}]);
		} catch (error) {
			this._logService.warn('[CloudProjects] Could not read the model list', error);
			if (this._models === request) {
				this._models = undefined;
			}
		}
	}

	/** The service refuses a change while a turn runs (and may for other reasons); the picker then returns to the accepted model. */
	private async _applyModel(session: CloudProjectsCoordinatorChatSession, modelId: string): Promise<void> {
		const resource = session.sessionResource;
		const previous = this._acceptedModels.get(resource);
		if (previous === modelId) {
			return;
		}
		const failure = await session.setModel(modelId);
		if (!failure) {
			this._acceptedModels.set(resource, modelId);
			return;
		}
		if (previous) {
			this._isRevertingModel = true;
			try {
				this._chatSessionsService.setSessionOption(resource, MODEL_OPTION_GROUP_ID, previous);
			} finally {
				this._isRevertingModel = false;
			}
		}
		this._notificationService.notify({
			severity: Severity.Warning,
			message: failure.kind === 'turnActive'
				? localize('cloudProjects.chat.modelBusy', "The model can't be changed while the coordinator is working. Try again when the turn finishes.")
				: failure.kind === 'unknownOutcome'
					? localize('cloudProjects.chat.modelUnknown', "It is not known whether the model was changed. Check the model picker and try again.")
					: localize('cloudProjects.chat.modelRefused', "The model couldn't be changed."),
		});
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
		if (!picked) {
			return undefined;
		}
		return await this._confirmRecovery(picked.action) ? picked.action : undefined;
	}

	/** Reconnecting changes nothing the user could lose; the other two say what they cost before they run. */
	private async _confirmRecovery(action: CloudProjectsRecoveryAction): Promise<boolean> {
		if (action === 'reconnect') {
			return true;
		}
		const { confirmed } = await this._dialogService.confirm(action === 'fresh'
			? {
				type: Severity.Warning,
				message: localize('cloudProjects.recover.fresh.confirm', "Start the coordinator fresh?"),
				detail: localize('cloudProjects.recover.fresh.confirm.detail', "The coordinator moves to a new sandbox and forgets the earlier conversation. Anything in the old sandbox that was not pushed is no longer available to it. The messages stay visible here."),
				primaryButton: localize({ key: 'cloudProjects.recover.fresh.confirm.button', comment: ['&& denotes a mnemonic'] }, "&&Start Fresh"),
			}
			: {
				type: Severity.Warning,
				message: localize('cloudProjects.recover.replace.confirm', "Replace the coordinator?"),
				detail: localize('cloudProjects.recover.replace.confirm.detail', "A new coordinator starts in a new sandbox with a limited handoff of the conversation. Work in the old sandbox that was not pushed is lost."),
				primaryButton: localize({ key: 'cloudProjects.recover.replace.confirm.button', comment: ['&& denotes a mnemonic'] }, "&&Replace Coordinator"),
			});
		return confirmed;
	}
}

registerWorkbenchContribution2(CloudProjectsChatContribution.ID, CloudProjectsChatContribution, WorkbenchPhase.AfterRestored);
