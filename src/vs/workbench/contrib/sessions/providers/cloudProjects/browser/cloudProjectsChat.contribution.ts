/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CancellationToken } from '../../../../../../base/common/cancellation.js';
import { Codicon } from '../../../../../../base/common/codicons.js';
import { Emitter, Event } from '../../../../../../base/common/event.js';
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
import { IChatAgentData, IChatAgentImplementation, IChatAgentRequest, IChatAgentService } from '../../../../chat/common/participants/chatAgents.js';
import { CLOUD_PROJECTS_ENABLED_SETTING, CLOUD_PROJECTS_USE_MOCK_SETTING } from '../../../common/cloudProjectsConstants.js';
import { CloudProjectsApiClient, createCloudProjectsAccessTokenProvider } from '../common/cloudProjectsApi.js';
import { getCloudProjectsCoordinatorResource, ICloudProjectRecovery, isCloudProjectModelPickable, CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, CLOUD_PROJECTS_WORKER_AGENT_ID, parseCloudProjectsCoordinatorResource } from '../common/cloudProjectsChat.js';
import { CloudProjectsChatClient, CloudProjectsRecoveryAction, ICloudProjectsChatBackend } from '../common/cloudProjectsChatApi.js';
import { CLOUD_PROJECTS_OPEN_PROJECT_SETTINGS_COMMAND, CLOUD_PROJECTS_OPEN_SESSION_COMMAND, CLOUD_PROJECTS_REVIEW_PROPOSAL_COMMAND } from '../common/cloudProjectsChatHistory.js';
import { buildCloudProjectModelPicker, CLOUD_PROJECTS_EFFORT_OPTION_GROUP_ID as EFFORT_OPTION_GROUP_ID, CLOUD_PROJECTS_MODEL_OPTION_GROUP_ID as MODEL_OPTION_GROUP_ID, getCloudProjectModelChangeBlock } from '../common/cloudProjectsModelPicker.js';
import { CloudProjectsMockChatBackend } from '../common/cloudProjectsChatMock.js';
import { CloudProjectsSharedRead } from '../common/cloudProjectsChatPolling.js';
import { CloudProjectsChatIdentity, getCloudProjectsChatIdentity } from './cloudProjectsChatIdentity.js';
import { createCloudProjectsTabVisibility } from './cloudProjectsChatTabVisibility.js';
import { CloudProjectsNeedsYou } from '../common/cloudProjectsNeedsYou.js';
import { CloudProjectsOutbox, ICloudProjectsOutboxEntry, ICloudProjectsOutboxStorage } from '../common/cloudProjectsOutbox.js';
import { CloudProjectsCoordinatorChatSession, describeFailure } from './cloudProjectsChatSession.js';
import { ICloudProject } from '../common/cloudProjects.js';
import { ICloudProjectsRequestService } from '../common/cloudProjectsRequestService.js';
import { ICloudProjectsService } from './cloudProjectsService.js';

const outboxStorageKey = 'cloudProjects.outbox';

/**
 * Presents project coordinator conversations in the chat surface. Inert unless
 * Cloud Projects is enabled; reading a conversation never starts a sandbox.
 */
export class CloudProjectsChatContribution extends Disposable implements IWorkbenchContribution {

	static readonly ID = 'workbench.contrib.cloudProjectsChat';

	private readonly _registration = this._register(new MutableDisposable<DisposableStore>());
	private readonly _draftRestores = this._register(new MutableDisposable());
	private readonly _sessions = new ResourceMap<CloudProjectsCoordinatorChatSession>();
	private readonly _onDidChangeSessions = this._register(new Emitter<void>());
	/** The model each open conversation last accepted, to restore the picker when a change is refused. */
	private readonly _acceptedModels = new ResourceMap<string>();
	/** The value each picker of a conversation shows, or that was last asked for. */
	private readonly _shownOptions = new ResourceMap<Map<string, string>>();
	/** The pickers of each open conversation that has models. */
	private readonly _optionGroups = new ResourceMap<readonly IChatSessionProviderOptionGroup[]>();
	/** Tells the option groups of the conversations apart; a number stays with its conversation, because the chat surface remembers values by group. */
	private readonly _optionGroupNumbers = new ResourceMap<number>();
	private _isRevertingModel = false;
	// One Inbox read serves every open conversation, whatever its project.
	private readonly _inboxSummary = new CloudProjectsSharedRead(() => this._cloudProjectsService.data.getInboxSummary(), 15_000);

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
			: new CloudProjectsChatClient(new CloudProjectsApiClient(createCloudProjectsAccessTokenProvider(this._authenticationService, this._defaultAccountService), this._requestService.fetch, undefined, this._logService));
		const outbox = store.add(new CloudProjectsOutbox(backend, this._createOutboxStorage()));
		// Loading a conversation picks up its undelivered messages; one that is loaded already did.
		store.add(this._cloudProjectsService.registerSendCheck(sessionId => !this._sessions.has(getCloudProjectsCoordinatorResource(sessionId)) && outbox.hasUndelivered(sessionId), Event.any<unknown>(outbox.onDidChange, this._onDidChangeSessions.event)));

		store.add(this._chatSessionsService.registerChatSessionContribution({
			type: CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE,
			name: CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE,
			displayName: getCloudProjectsChatIdentity(false).displayName,
			description: localize('cloudProjects.chat.description', "Chat with a project's coordinator."),
			hideFromSessionTypePicker: true,
			icon: '$(organization)',
			canDelegate: false,
			supportsDelegation: false,
			// The service picks the model, so sending must not depend on models being available in VS Code.
			supportsAutoModel: true,
		}));
		// Only gives a worker's conversation its own words: it is never opened as a session type of its own.
		const worker = getCloudProjectsChatIdentity(true);
		store.add(this._chatSessionsService.registerChatSessionContribution({
			type: worker.id,
			name: worker.id,
			displayName: worker.displayName,
			description: localize('cloudProjects.chat.worker.description', "Chat with one of a project's workers."),
			hideFromSessionTypePicker: true,
			icon: '$(comment)',
			inputPlaceholder: worker.inputPlaceholder,
			welcomeTitle: worker.displayName,
			welcomeMessage: localize('cloudProjects.chat.worker.welcome', "Messages you send here go to this worker, not to the project coordinator."),
			canDelegate: false,
			supportsDelegation: false,
			supportsAutoModel: true,
		}));
		const identity = store.add(new CloudProjectsChatIdentity(this._chatWidgetService, resource => this._sessions.get(resource)?.isWorker));
		store.add(this._cloudProjectsService.model.onDidChange(() => identity.update()));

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
				const value = e.updates.get(this._getOptionGroupId(session.sessionResource, groupId));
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
					workerParticipant: CLOUD_PROJECTS_WORKER_AGENT_ID,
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
					// A conversation no project lists as its coordinator belongs to a worker; unknown until the projects are read.
					isWorker: () => this._cloudProjectsService.model.state.kind === 'ready' && !this._findProject(sessionId),
					getCoordinatorInfo: () => this._cloudProjectsService.model.getCoordinatorInfo(sessionId),
					checkProjectGone: async () => {
						const model = this._cloudProjectsService.model;
						await model.refresh({ background: true, afterCurrent: true });
						return model.isCoordinatorGone(sessionId) ? 'deleted' : undefined;
					},
					close: () => void closeCloudProjectsChatEditors(this._editorService, sessionResource),
					pickRecovery: (recovery, isWorker) => this._pickRecovery(recovery, isWorker),
					needsYou: new CloudProjectsNeedsYou(
						async () => {
							const project = this._findProject(sessionId);
							if (!project) {
								throw new Error('The project is not known.');
							}
							return (await this._inboxSummary.read()).projects.find(entry => entry.projectId === project.projectId)?.open ?? 0;
						},
						() => {
							const project = this._findProject(sessionId);
							if (project) {
								this._cloudProjectsService.sections.find(section => section.id === 'inbox')?.open(project);
							}
						}),
					logService: this._logService,
					tabVisibility: createCloudProjectsTabVisibility(this._chatWidgetService, sessionResource),
				});
				this._sessions.set(sessionResource, session);
				this._onDidChangeSessions.fire();
				const listeners = new DisposableStore();
				listeners.add(session.onWillDispose(() => {
					listeners.dispose();
					if (this._sessions.get(sessionResource) === session) {
						this._sessions.delete(sessionResource);
						this._setOptionGroups(sessionResource, undefined);
						this._onDidChangeSessions.fire();
					}
				}));
				listeners.add(session.onDidChangeIsWorker(() => identity.update()));
				await session.load();
				// The chat surface only offers a picker for an option the session has set, so the first values are handed over with the session.
				session.options = this._publishModels(session);
				listeners.add(session.onDidChangeModels(() => this._publishModels(session)));
				return session;
			},
		}));

		const agent: IChatAgentImplementation = {
			invoke: async (request, progress, _history, token: CancellationToken) => {
				const session = this._sessions.get(request.sessionResource);
				if (!session) {
					return { errorDetails: { message: localize('cloudProjects.chat.noSession', "This conversation is not open."), isExpectedError: true } };
				}
				return session.send(request, parts => progress(parts), token);
			},
		};
		store.add(this._chatAgentService.registerDynamicAgent(this._createAgentData(false), agent));
		store.add(this._chatAgentService.registerDynamicAgent(this._createAgentData(true), agent));
		store.add({ dispose: () => { for (const session of this._sessions.values()) { session.dispose(); } this._sessions.clear(); } });
	}

	private _createAgentData(isWorker: boolean): IChatAgentData {
		const { id, displayName } = getCloudProjectsChatIdentity(isWorker);
		return {
			id,
			name: id,
			fullName: displayName,
			description: isWorker ? localize('cloudProjects.chat.worker.description', "Chat with one of a project's workers.") : localize('cloudProjects.chat.description', "Chat with a project's coordinator."),
			extensionId: new ExtensionIdentifier('vscode.cloud-projects'),
			extensionVersion: undefined,
			extensionPublisherId: 'vscode',
			extensionDisplayName: displayName,
			isDefault: false,
			isDynamic: true,
			isCore: true,
			metadata: { themeIcon: isWorker ? Codicon.comment : Codicon.organization },
			slashCommands: [],
			locations: [ChatAgentLocation.Chat],
			modes: [ChatModeKind.Agent, ChatModeKind.Ask],
			disambiguation: [],
		};
	}

	/** The number, not the session id, keeps groups apart: group ids end up in context keys and telemetry. */
	private _getOptionGroupId(resource: URI, groupId: string): string {
		let number = this._optionGroupNumbers.get(resource);
		if (number === undefined) {
			number = this._optionGroupNumbers.size + 1;
			this._optionGroupNumbers.set(resource, number);
		}
		return `${groupId}.${number}`;
	}

	/**
	 * The chat surface keeps one list of option groups for all conversations of a type, and shows in each only the groups that
	 * conversation has a value for. So every open conversation contributes its own groups, which stay while it is open.
	 */
	private _setOptionGroups(resource: URI, groups: readonly IChatSessionProviderOptionGroup[] | undefined): void {
		if (groups) {
			this._optionGroups.set(resource, groups);
		} else {
			this._acceptedModels.delete(resource);
			this._shownOptions.delete(resource);
			if (!this._optionGroups.delete(resource)) {
				return;
			}
		}
		const all = [...this._optionGroups.values()].flat();
		this._chatSessionsService.setOptionGroupsForSessionType(CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, 0, all.length ? all : undefined);
	}

	/**
	 * Offers the models the service reports for this conversation and returns the values the pickers show; reading never wakes the sandbox.
	 * Without a model list there is no picker and sending still works, because the service picks the model.
	 */
	private _publishModels(session: CloudProjectsCoordinatorChatSession): ReadonlyMap<string, string> | undefined {
		if (this._sessions.get(session.sessionResource) !== session) {
			return undefined;
		}
		const picker = buildCloudProjectModelPicker({
			selection: session.modelSelection,
			config: session.modelConfig,
			sessionStatus: session.sessionStatus,
			writable: this._cloudProjectsService.model.writable,
			isWorker: session.isWorker,
		});
		if (!picker) {
			this._setOptionGroups(session.sessionResource, undefined);
			return undefined;
		}
		const currentId = picker.values.get(MODEL_OPTION_GROUP_ID);
		this._acceptedModels.set(session.sessionResource, currentId ?? '');
		this._shownOptions.set(session.sessionResource, new Map(picker.values));
		const groups: IChatSessionProviderOptionGroup[] = picker.groups.map(group => {
			const items: IChatSessionProviderOptionItem[] = group.items.map(item => ({ ...item }));
			return { id: this._getOptionGroupId(session.sessionResource, group.id), name: group.name, description: group.description, items, selected: items.find(item => item.id === picker.values.get(group.id)) };
		});
		this._setOptionGroups(session.sessionResource, groups);
		const values = new Map([...picker.values].map(([groupId, value]): [string, string] => [this._getOptionGroupId(session.sessionResource, groupId), value]));
		this._syncSessionOptions(session.sessionResource, values);
		return values;
	}

	/** Keeps the values the pickers show equal to what the service reported, without treating that as a request to change the model. */
	private _syncSessionOptions(resource: URI, values: ReadonlyMap<string, string>): void {
		this._isRevertingModel = true;
		try {
			this._chatSessionsService.updateSessionOptions(resource, values);
		} finally {
			this._isRevertingModel = false;
		}
	}

	/** The service refuses a change while a turn runs (and for other reasons); the picker then returns to the accepted choice and the reason is shown. */
	private async _applyModel(session: CloudProjectsCoordinatorChatSession, groupId: string, value: string): Promise<void> {
		const resource = session.sessionResource;
		const selection = session.modelSelection;
		const shown = this._shownOptions.get(resource);
		// Opening a conversation reports its values as if they were chosen. Only a different value is a request.
		if (shown?.get(groupId) === value) {
			return;
		}
		const blocked = getCloudProjectModelChangeBlock({ selection, sessionStatus: session.sessionStatus, writable: this._cloudProjectsService.model.writable, isWorker: session.isWorker });
		if (blocked) {
			this._publishModels(session);
			this._notificationService.notify({ severity: Severity.Warning, message: blocked });
			return;
		}
		const currentModel = this._acceptedModels.get(resource) ?? selection?.current?.id;
		const modelId = groupId === MODEL_OPTION_GROUP_ID ? value : currentModel;
		if (!modelId || groupId === MODEL_OPTION_GROUP_ID && modelId === currentModel) {
			return;
		}
		const choice = selection?.choices.find(candidate => candidate.id === modelId);
		if (choice && !isCloudProjectModelPickable(choice)) {
			this._publishModels(session);
			this._notificationService.notify({ severity: Severity.Warning, message: choice.unavailableReason ?? describeFailure({ kind: 'modelUnavailable' }, session.isWorker) });
			return;
		}
		shown?.set(groupId, value);
		const reasoningEffort = groupId === EFFORT_OPTION_GROUP_ID ? value : undefined;
		const failure = await session.setModel(modelId, { reasoningEffort });
		if (!failure) {
			if (this._sessions.get(resource) === session) {
				this._acceptedModels.set(resource, modelId);
			}
			return;
		}
		// Show what the service has now, not what was asked for; an unconfirmed change is read back before the picker settles.
		this._publishModels(session);
		void session.refresh().then(() => this._publishModels(session));
		this._notificationService.notify({
			severity: Severity.Warning,
			message: failure.kind === 'turnActive'
				? session.isWorker
					? localize('cloudProjects.chat.modelBusy.worker', "The model can't be changed while the worker is working. Try again when the turn finishes.")
					: localize('cloudProjects.chat.modelBusy', "The model can't be changed while the coordinator is working. Try again when the turn finishes.")
				: failure.kind === 'unknownOutcome'
					? localize('cloudProjects.chat.modelUnknown', "It is not known whether the model was changed. Check the model picker and try again.")
					: failure.kind === 'rejected'
						? localize('cloudProjects.chat.modelRefused', "The model couldn't be changed.")
						: describeFailure(failure, session.isWorker),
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

	private async _pickRecovery(recovery: ICloudProjectRecovery, isWorker: boolean): Promise<CloudProjectsRecoveryAction | undefined> {
		const items: (IQuickPickItem & { action: CloudProjectsRecoveryAction })[] = [];
		if (recovery.canReconnect) {
			items.push({ action: 'reconnect', label: localize('cloudProjects.recover.reconnect', "Reconnect"), detail: localize('cloudProjects.recover.reconnect.detail', "Keeps the current sandbox and everything in it.") });
		}
		if (recovery.canStartFresh) {
			items.push({ action: 'fresh', label: localize('cloudProjects.recover.fresh', "Start Fresh"), detail: isWorker ? localize('cloudProjects.recover.fresh.detail.worker', "Uses a new sandbox. The worker forgets the earlier conversation.") : localize('cloudProjects.recover.fresh.detail', "Uses a new sandbox. The coordinator forgets the earlier conversation.") });
		}
		if (recovery.canReplace) {
			items.push({ action: 'replacement', label: isWorker ? localize('cloudProjects.recover.replace.worker', "Replace Worker") : localize('cloudProjects.recover.replace', "Replace Coordinator"), detail: localize('cloudProjects.recover.replace.detail', "Uses a new sandbox with a limited handoff. Work that was not pushed is lost.") });
		}
		const picked = await this._quickInputService.pick(items, { placeHolder: isWorker ? localize('cloudProjects.recover.placeholder.worker', "Choose how to recover the worker") : localize('cloudProjects.recover.placeholder', "Choose how to recover the coordinator") });
		if (!picked) {
			return undefined;
		}
		return await this._confirmRecovery(picked.action, isWorker) ? picked.action : undefined;
	}

	/** Reconnecting changes nothing the user could lose; the other two say what they cost before they run. */
	private async _confirmRecovery(action: CloudProjectsRecoveryAction, isWorker: boolean): Promise<boolean> {
		if (action === 'reconnect') {
			return true;
		}
		const { confirmed } = await this._dialogService.confirm(action === 'fresh'
			? {
				type: Severity.Warning,
				message: isWorker ? localize('cloudProjects.recover.fresh.confirm.worker', "Start the worker fresh?") : localize('cloudProjects.recover.fresh.confirm', "Start the coordinator fresh?"),
				detail: isWorker
					? localize('cloudProjects.recover.fresh.confirm.detail.worker', "The worker moves to a new sandbox and forgets the earlier conversation. Anything in the old sandbox that was not pushed is no longer available to it. The messages stay visible here.")
					: localize('cloudProjects.recover.fresh.confirm.detail', "The coordinator moves to a new sandbox and forgets the earlier conversation. Anything in the old sandbox that was not pushed is no longer available to it. The messages stay visible here."),
				primaryButton: localize({ key: 'cloudProjects.recover.fresh.confirm.button', comment: ['&& denotes a mnemonic'] }, "&&Start Fresh"),
			}
			: {
				type: Severity.Warning,
				message: isWorker ? localize('cloudProjects.recover.replace.confirm.worker', "Replace the worker?") : localize('cloudProjects.recover.replace.confirm', "Replace the coordinator?"),
				detail: isWorker
					? localize('cloudProjects.recover.replace.confirm.detail.worker', "A new worker starts in a new sandbox with a limited handoff of the conversation. Work in the old sandbox that was not pushed is lost. The messages stay visible here.")
					: localize('cloudProjects.recover.replace.confirm.detail', "A new coordinator starts in a new sandbox with a limited handoff of the conversation. Work in the old sandbox that was not pushed is lost. The messages stay visible here."),
				primaryButton: isWorker
					? localize({ key: 'cloudProjects.recover.replace.confirm.button.worker', comment: ['&& denotes a mnemonic'] }, "&&Replace Worker")
					: localize({ key: 'cloudProjects.recover.replace.confirm.button', comment: ['&& denotes a mnemonic'] }, "&&Replace Coordinator"),
			});
		return confirmed;
	}
}

registerWorkbenchContribution2(CloudProjectsChatContribution.ID, CloudProjectsChatContribution, WorkbenchPhase.AfterRestored);
