/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CancellationToken } from '../../../../../../base/common/cancellation.js';
import { Codicon } from '../../../../../../base/common/codicons.js';
import { Disposable, DisposableStore, MutableDisposable, toDisposable } from '../../../../../../base/common/lifecycle.js';
import { ResourceMap } from '../../../../../../base/common/map.js';
import { disposableTimeout } from '../../../../../../base/common/async.js';
import { onUnexpectedError } from '../../../../../../base/common/errors.js';
import { URI } from '../../../../../../base/common/uri.js';
import { localize } from '../../../../../../nls.js';
import { CommandsRegistry } from '../../../../../../platform/commands/common/commands.js';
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
import { IEditorService } from '../../../../../services/editor/common/editorService.js';
import { closeCloudProjectsChatEditors } from './cloudProjectsChatEditors.js';
import { IChatWidgetService } from '../../../../chat/browser/chat.js';
import { isImageVariableEntry } from '../../../../chat/common/attachments/chatVariableEntries.js';
import { IChatSession, IChatSessionProviderOptionGroup, IChatSessionProviderOptionItem, IChatSessionsService } from '../../../../chat/common/chatSessionsService.js';
import { ChatAgentLocation, ChatModeKind } from '../../../../chat/common/constants.js';
import { IChatAgentData, IChatAgentRequest, IChatAgentService } from '../../../../chat/common/participants/chatAgents.js';
import { CLOUD_PROJECTS_ENABLED_SETTING, CLOUD_PROJECTS_USE_MOCK_SETTING } from '../../../common/cloudProjectsConstants.js';
import { CloudProjectsApiClient, createCloudProjectsAccessTokenProvider } from '../common/cloudProjectsApi.js';
import { ICloudProjectRecovery, isCloudProjectModelPickable, CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, parseCloudProjectsCoordinatorResource } from '../common/cloudProjectsChat.js';
import { CloudProjectsChatClient, CloudProjectsRecoveryAction, ICloudProjectsChatBackend } from '../common/cloudProjectsChatApi.js';
import { CLOUD_PROJECTS_OPEN_PROJECT_SETTINGS_COMMAND, CLOUD_PROJECTS_OPEN_SESSION_COMMAND, CLOUD_PROJECTS_REVIEW_PROPOSAL_COMMAND } from '../common/cloudProjectsChatHistory.js';
import { CloudProjectsMockChatBackend } from '../common/cloudProjectsChatMock.js';
import { CloudProjectsOutbox, ICloudProjectsOutboxEntry, ICloudProjectsOutboxStorage } from '../common/cloudProjectsOutbox.js';
import { CloudProjectsCoordinatorChatSession, describeFailure } from './cloudProjectsChatSession.js';
import { ICloudProject } from '../common/cloudProjects.js';
import { ICloudProjectsRequestService } from '../common/cloudProjectsRequestService.js';
import { ICloudProjectsService } from './cloudProjectsService.js';

const MODEL_OPTION_GROUP_ID = 'model';
const EFFORT_OPTION_GROUP_ID = 'reasoningEffort';
const outboxStorageKey = 'cloudProjects.outbox';

/**
 * Presents project coordinator conversations in the chat surface. Inert unless
 * Cloud Projects is enabled; reading a conversation never starts a sandbox.
 */
class CloudProjectsChatContribution extends Disposable implements IWorkbenchContribution {

	static readonly ID = 'workbench.contrib.cloudProjectsChat';

	private readonly _registration = this._register(new MutableDisposable<DisposableStore>());
	private readonly _draftRestores = this._register(new MutableDisposable());
	private readonly _sessions = new ResourceMap<CloudProjectsCoordinatorChatSession>();
	/** The model each open conversation last accepted, to restore the picker when a change is refused. */
	private readonly _acceptedModels = new ResourceMap<string>();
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
		@IChatWidgetService private readonly _chatWidgetService: IChatWidgetService,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@ICloudProjectsRequestService private readonly _requestService: ICloudProjectsRequestService,
		@IEditorService private readonly _editorService: IEditorService,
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
			: new CloudProjectsChatClient(new CloudProjectsApiClient(createCloudProjectsAccessTokenProvider(this._authenticationService, this._defaultAccountService), this._requestService.fetch));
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
			// The service picks the model, so sending must not depend on models being available in VS Code.
			supportsAutoModel: true,
		}));

		store.add(toDisposable(() => this._chatSessionsService.setOptionGroupsForSessionType(CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, 0, undefined)));
		store.add(CommandsRegistry.registerCommand(CLOUD_PROJECTS_OPEN_SESSION_COMMAND, (_accessor, coordinatorSessionId: unknown, sessionId: unknown) => {
			const project = this._findProject(coordinatorSessionId);
			if (project && typeof sessionId === 'string' && sessionId) {
				this._cloudProjectsService.requestOpenSession({ project, sessionId });
			}
		}));
		store.add(CommandsRegistry.registerCommand(CLOUD_PROJECTS_OPEN_PROJECT_SETTINGS_COMMAND, (_accessor, coordinatorSessionId: unknown) => this._openProjectSettings(coordinatorSessionId)));
		// The Automations section lists the project's proposals; it has no way yet to focus one.
		store.add(CommandsRegistry.registerCommand(CLOUD_PROJECTS_REVIEW_PROPOSAL_COMMAND, (_accessor, coordinatorSessionId: unknown, proposalId: unknown) => {
			const project = this._findProject(coordinatorSessionId);
			if (project && typeof proposalId === 'string' && proposalId) {
				this._cloudProjectsService.sections.find(section => section.id === 'automations')?.open(project);
			}
		}));
		store.add(this._chatSessionsService.onDidChangeSessionOptions(e => {
			const session = this._sessions.get(e.sessionResource);
			if (!session || this._isRevertingModel) {
				return;
			}
			for (const groupId of [MODEL_OPTION_GROUP_ID, EFFORT_OPTION_GROUP_ID]) {
				const value = e.updates.get(groupId);
				if (value) {
					void this._applyModel(session, groupId, typeof value === 'string' ? value : value.id);
				}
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
					onCoordinatorReplaced: () => void this._cloudProjectsService.model.refresh(),
					readEffectiveAutonomy: async () => {
						const project = this._findProject(sessionId);
						return project ? (await this._cloudProjectsService.data.getProjectSettings(project.projectId)).effectiveAutonomy : undefined;
					},
					acceptsImages: true,
					restoreDraft: request => this._restoreDraft(request),
					openProjectSettings: async () => this._openProjectSettings(sessionId),
					getCoordinatorInfo: () => this._cloudProjectsService.model.getCoordinatorInfo(sessionId),
					checkProjectGone: async () => {
						const model = this._cloudProjectsService.model;
						await model.refresh({ background: true, afterCurrent: true });
						return model.isCoordinatorGone(sessionId) ? 'deleted' : undefined;
					},
					close: () => void closeCloudProjectsChatEditors(this._editorService, sessionResource),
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
				this._publishModels(session);
				session.onDidChangeModels(() => this._publishModels(session));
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

	/** Offers the models the service reports for this conversation; reading never wakes the sandbox. Only pickable models can be chosen. */
	private _publishModels(session: CloudProjectsCoordinatorChatSession): void {
		const selection = session.modelSelection;
		if (!selection?.choices.length) {
			this._chatSessionsService.setOptionGroupsForSessionType(CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, 0, undefined);
			return;
		}
		const currentId = selection.current?.id;
		this._acceptedModels.set(session.sessionResource, currentId ?? '');
		const items: IChatSessionProviderOptionItem[] = selection.choices.map(choice => ({
			id: choice.id,
			name: choice.name,
			description: choice.unavailableReason,
			locked: !isCloudProjectModelPickable(choice),
		}));
		if (currentId && !items.some(item => item.id === currentId) && selection.current) {
			items.unshift({ id: currentId, name: selection.current.name, locked: true });
		}
		const groups: IChatSessionProviderOptionGroup[] = [{
			id: MODEL_OPTION_GROUP_ID,
			name: localize('cloudProjects.chat.model', "Model"),
			description: selection.unavailableReason ?? localize('cloudProjects.chat.model.description', "The model the coordinator uses for its next turns."),
			items,
			selected: items.find(item => item.id === currentId),
		}];
		const effort = currentId ? session.modelConfig?.options.find(option => option.modelIds.includes(currentId))?.reasoningEffort : undefined;
		if (effort) {
			const effortItems = effort.values.map(value => ({ id: value, name: effort.labels[value] ?? value }));
			groups.push({
				id: EFFORT_OPTION_GROUP_ID,
				name: localize('cloudProjects.chat.effort', "Reasoning Effort"),
				description: localize('cloudProjects.chat.effort.description', "How much the model reasons before it answers."),
				items: effortItems,
				selected: effortItems.find(item => item.id === (session.modelConfig?.current.reasoningEffort ?? effort.default)),
			});
		}
		this._chatSessionsService.setOptionGroupsForSessionType(CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, 0, groups);
	}

	/** The service refuses a change while a turn runs (and for other reasons); the picker then returns to the accepted choice and the reason is shown. */
	private async _applyModel(session: CloudProjectsCoordinatorChatSession, groupId: string, value: string): Promise<void> {
		const resource = session.sessionResource;
		const selection = session.modelSelection;
		const currentModel = this._acceptedModels.get(resource) ?? selection?.current?.id;
		const modelId = groupId === MODEL_OPTION_GROUP_ID ? value : currentModel;
		if (!modelId || groupId === MODEL_OPTION_GROUP_ID && modelId === currentModel) {
			return;
		}
		const choice = selection?.choices.find(candidate => candidate.id === modelId);
		if (choice && !isCloudProjectModelPickable(choice)) {
			this._revertOption(resource, groupId, groupId === MODEL_OPTION_GROUP_ID ? currentModel : session.modelConfig?.current.reasoningEffort);
			this._notificationService.notify({ severity: Severity.Warning, message: choice.unavailableReason ?? describeFailure({ kind: 'modelUnavailable' }) });
			return;
		}
		const reasoningEffort = groupId === EFFORT_OPTION_GROUP_ID ? value : undefined;
		const failure = await session.setModel(modelId, { reasoningEffort });
		if (!failure) {
			this._acceptedModels.set(resource, modelId);
			return;
		}
		this._revertOption(resource, groupId, groupId === MODEL_OPTION_GROUP_ID ? currentModel : session.modelConfig?.current.reasoningEffort);
		this._notificationService.notify({
			severity: Severity.Warning,
			message: failure.kind === 'turnActive'
				? localize('cloudProjects.chat.modelBusy', "The model can't be changed while the coordinator is working. Try again when the turn finishes.")
				: failure.kind === 'unknownOutcome'
					? localize('cloudProjects.chat.modelUnknown', "It is not known whether the model was changed. Check the model picker and try again.")
					: failure.kind === 'rejected'
						? localize('cloudProjects.chat.modelRefused', "The model couldn't be changed.")
						: describeFailure(failure),
		});
	}

	private _revertOption(resource: URI, groupId: string, previous: string | undefined): void {
		if (!previous) {
			return;
		}
		this._isRevertingModel = true;
		try {
			this._chatSessionsService.setSessionOption(resource, groupId, previous);
		} finally {
			this._isRevertingModel = false;
		}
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

	/** Puts a refused message and its images back in the input once the widget has cleared it. */
	private _restoreDraft(request: IChatAgentRequest): void {
		const widget = this._chatWidgetService.getWidgetBySessionResource(request.sessionResource);
		if (!widget) {
			return;
		}
		this._draftRestores.value = disposableTimeout(() => {
			const current = widget.getInput();
			if (current && current !== request.message) {
				return;
			}
			widget.input.setValue(request.message, false);
			const attachments = request.variables.variables.filter(isImageVariableEntry);
			if (attachments.length && !widget.input.attachmentModel.attachments.length) {
				void widget.input.restoreAttachments(attachments).catch(onUnexpectedError);
			}
		}, 0);
	}

	private _findProject(coordinatorSessionId: unknown): ICloudProject | undefined {
		const state = this._cloudProjectsService.model.state;
		if (state.kind !== 'ready' || typeof coordinatorSessionId !== 'string') {
			return undefined;
		}
		return [...state.projects, ...state.shared].find(candidate => candidate.coordinator?.sessionId === coordinatorSessionId);
	}

	private _openProjectSettings(coordinatorSessionId: unknown): void {
		const project = this._findProject(coordinatorSessionId);
		if (project) {
			this._cloudProjectsService.sections.find(section => section.id === 'settings')?.open(project);
		}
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
				detail: localize('cloudProjects.recover.replace.confirm.detail', "A new coordinator starts in a new sandbox with a limited handoff of the conversation. Work in the old sandbox that was not pushed is lost. The messages stay visible here."),
				primaryButton: localize({ key: 'cloudProjects.recover.replace.confirm.button', comment: ['&& denotes a mnemonic'] }, "&&Replace Coordinator"),
			});
		return confirmed;
	}
}

registerWorkbenchContribution2(CloudProjectsChatContribution.ID, CloudProjectsChatContribution, WorkbenchPhase.AfterRestored);
