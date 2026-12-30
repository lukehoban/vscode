/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { timeout, RunOnceScheduler } from '../../../../../../base/common/async.js';
import { CancellationToken } from '../../../../../../base/common/cancellation.js';
import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { IObservable, observableValue } from '../../../../../../base/common/observable.js';
import { URI } from '../../../../../../base/common/uri.js';
import { localize } from '../../../../../../nls.js';
import { ILogService } from '../../../../../../platform/log/common/log.js';
import { IChatSessionHistoryStatus } from '../../../../../../platform/chat/common/chatSessionHistory.js';
import { isImageVariableEntry } from '../../../../chat/common/attachments/chatVariableEntries.js';
import { IChatAgentRequest, IChatAgentResult } from '../../../../chat/common/participants/chatAgents.js';
import { IChatProgress } from '../../../../chat/common/chatService/chatService.js';
import { IChatSession, IChatSessionHistoryItem } from '../../../../chat/common/chatSessionsService.js';
import { ICloudProjectMessage } from '../common/cloudProjects.js';
import { CloudProjectsRecoveryAction, ICloudProjectsChatBackend } from '../common/cloudProjectsChatApi.js';
import {
	canSendInCloudProjectsChatState,
	classifyCloudProjectsSendFailure,
	CloudProjectsChatState,
	CloudProjectsCommandKind,
	CloudProjectsSendFailure,
	deriveCloudProjectsChatState,
	didCloudProjectHistoryReset,
	getCloudProjectsStreamedDelta,
	groupCloudProjectMessagesIntoTurns,
	ICloudProjectChatSnapshot,
	ICloudProjectModelConfig,
	ICloudProjectModelSelection,
	createCloudProjectsModelPayload,
	ICloudProjectHistoryInfo,
	ICloudProjectRecovery,
	mergeCloudProjectMessages,
	validateCloudProjectsAttachments,
} from '../common/cloudProjectsChat.js';
import {
	createCloudProjectsHistory,
	createCloudProjectsMarkdown,
	getCloudProjectsToolProgress,
	isCloudProjectsPermissionConfirmationData,
} from '../common/cloudProjectsChatHistory.js';
import { CloudProjectsOutbox, ICloudProjectsOutboxEntry } from '../common/cloudProjectsOutbox.js';

const pollIntervalMs = 2000;
const streamPollIntervalMs = 1500;
/** How long a send waits for the coordinator to show any activity before it leaves the rest to ordinary polling. */
const noActivityTimeoutMs = 90_000;

/** What the project's own listing knows about its coordinator, which the conversation itself does not carry. */
export interface ICloudProjectsCoordinatorInfo {
	readonly hold?: { readonly resetAt?: string };
	readonly projectStopped?: boolean;
}

export interface ICloudProjectsChatSessionOptions {
	readonly sessionResource: URI;
	readonly sessionId: string;
	readonly participant: string;
	readonly backend: ICloudProjectsChatBackend;
	readonly outbox: CloudProjectsOutbox;
	readonly getCoordinatorInfo?: () => ICloudProjectsCoordinatorInfo | undefined;
	/** Lets the user choose how a failed coordinator recovers; `undefined` when they decline. */
	readonly pickRecovery: (recovery: ICloudProjectRecovery) => Promise<CloudProjectsRecoveryAction | undefined>;
	readonly logService: ILogService;
}

export function describeFailure(failure: CloudProjectsSendFailure): string {
	switch (failure.kind) {
		case 'unknownOutcome':
			return localize('cloudProjects.chat.unknownOutcome', "It is not known whether your message was sent. Check the conversation, then retry to send it again.");
		case 'turnActive':
			return localize('cloudProjects.chat.turnActive', "The coordinator is busy with a turn. Try again in a moment.");
		case 'sessionNotReady':
			return localize('cloudProjects.chat.sessionNotReady', "The coordinator isn't ready yet. Try again in a moment.");
		case 'notAuthorized':
			return localize('cloudProjects.chat.notAuthorized', "Your GitHub account is not authorized to use this conversation.");
		case 'signedOut':
			return localize('cloudProjects.chat.signedOut', "Sign in to GitHub in VS Code to continue.");
		case 'modelUnavailable':
			return localize('cloudProjects.chat.modelUnavailable', "That model isn't available for this conversation. Choose another model.");
		case 'modelConfigUnavailable':
			return localize('cloudProjects.chat.modelConfigUnavailable', "That model doesn't support the chosen settings. Choose different settings.");
		case 'archived':
			return localize('cloudProjects.chat.archivedFailure', "This conversation is archived. Restore it to continue.");
		case 'sessionStopped':
			return localize('cloudProjects.chat.sessionStopped', "The coordinator has stopped. It needs a new worker before it can continue.");
		case 'rejected':
			return failure.message || localize('cloudProjects.chat.rejected', "The message was not accepted.");
	}
}

/**
 * A project coordinator's conversation, presented by the Agents window's chat
 * surface. Opening it only reads: the transcript is fetched and, while the
 * coordinator works, polled; nothing here starts a sandbox until the user sends.
 */
export class CloudProjectsCoordinatorChatSession extends Disposable implements IChatSession {

	private readonly _onWillDispose = this._register(new Emitter<void>());
	readonly onWillDispose: Event<void> = this._onWillDispose.event;
	private readonly _onDidChangeModels = this._register(new Emitter<void>());
	/** Fires when a read changed the models on offer, the current model or its settings. */
	readonly onDidChangeModels: Event<void> = this._onDidChangeModels.event;

	get modelSelection(): ICloudProjectModelSelection | undefined { return this._snapshot?.modelSelection; }
	get modelConfig(): ICloudProjectModelConfig | undefined { return this._snapshot?.modelConfig; }

	private readonly _onDidChangeHistory = this._register(new Emitter<readonly IChatSessionHistoryItem[]>());
	readonly onDidChangeHistory: Event<readonly IChatSessionHistoryItem[]> = this._onDidChangeHistory.event;

	readonly preserveHistoryItemIdentity = true;

	private readonly _olderHistoryCursor = observableValue<string | undefined>(this, undefined);
	readonly olderHistoryCursor: IObservable<string | undefined> = this._olderHistoryCursor;
	private readonly _olderHistoryUnavailable = observableValue<boolean>(this, false);
	readonly olderHistoryUnavailable: IObservable<boolean> = this._olderHistoryUnavailable;
	private readonly _historyStatus = observableValue<IChatSessionHistoryStatus | undefined>(this, undefined);
	readonly historyStatus: IObservable<IChatSessionHistoryStatus | undefined> = this._historyStatus;
	private readonly _isInputBlocked = observableValue<boolean>(this, false);
	readonly isInputBlocked: IObservable<boolean> = this._isInputBlocked;

	private _history: readonly IChatSessionHistoryItem[] = [];
	private _historySignature = '';
	private _title: string | undefined;
	private _snapshot: ICloudProjectChatSnapshot | undefined;
	private _loadError: unknown;
	private _state: CloudProjectsChatState = { kind: 'ready' };
	private _historyInfo: ICloudProjectHistoryInfo | undefined;
	/** The newest window of the transcript, as the last poll returned it. */
	private _recent: readonly ICloudProjectMessage[] = [];
	/** Older pages, read on request. */
	private _older: readonly ICloudProjectMessage[] = [];
	private _before: string | undefined;
	private _predecessor: string | undefined;
	private readonly _visitedPredecessors = new Set<string>();
	private readonly _restoredMessages = new Map<string, ICloudProjectMessage>();
	private _streamingSends = 0;
	private _refreshing: Promise<void> | undefined;
	private _isDisposed = false;

	private readonly _poller = this._register(new RunOnceScheduler(() => void this._refresh(), pollIntervalMs));

	constructor(private readonly _options: ICloudProjectsChatSessionOptions) {
		super();
		this._register(this._options.outbox.onDidChange(sessionId => {
			if (sessionId === this._options.sessionId) {
				this._updateStatus();
			}
		}));
	}

	get sessionResource(): URI {
		return this._options.sessionResource;
	}

	get title(): string | undefined {
		return this._title;
	}

	get history(): readonly IChatSessionHistoryItem[] {
		return this._history;
	}

	get state(): CloudProjectsChatState {
		return this._state;
	}

	get loadOlderHistory(): () => Promise<void> {
		return () => this._loadOlder();
	}

	/** Reads the transcript for the first time. Failure is a state of the chat, not an error. */
	async load(): Promise<void> {
		await this._refresh();
		void this._options.outbox.reconcile(this._options.sessionId);
	}

	/** Reads the newest transcript window again; reads never wake the sandbox. */
	refresh(): Promise<void> {
		return this._refresh();
	}

	private _refresh(): Promise<void> {
		return this._refreshing ??= this._doRefresh().finally(() => {
			this._refreshing = undefined;
		});
	}

	private async _doRefresh(): Promise<void> {
		try {
			const snapshot = await this._options.backend.getSnapshot(this._options.sessionId);
			this._loadError = undefined;
			if (snapshot) {
				await this._applySnapshot(snapshot);
			}
		} catch (error) {
			this._loadError = error;
			this._options.logService.warn(`[CloudProjects] Could not read conversation ${this._options.sessionId}`, error);
		}
		if (this._isDisposed) {
			return;
		}
		this._recompute();
		this._ensurePolling();
	}

	private async _applySnapshot(snapshot: ICloudProjectChatSnapshot): Promise<void> {
		if (didCloudProjectHistoryReset(this._historyInfo, snapshot.history)) {
			this._older = [];
			this._restoredMessages.clear();
			this._visitedPredecessors.clear();
			this._before = undefined;
			this._historyInfo = undefined;
		}
		if (!this._historyInfo || this._older.length === 0) {
			this._before = snapshot.history.before;
			this._predecessor = snapshot.history.predecessor;
		}
		this._historyInfo = snapshot.history;
		const modelsChanged = JSON.stringify([this._snapshot?.modelSelection, this._snapshot?.modelConfig]) !== JSON.stringify([snapshot.modelSelection, snapshot.modelConfig]);
		this._snapshot = snapshot;
		if (modelsChanged) {
			this._onDidChangeModels.fire();
		}
		this._title = snapshot.session.title;
		this._recent = await this._restoreMessages(snapshot.session.messages);
	}

	/** Shortened messages are rebuilt from verified slices; one that fails keeps its shortened text. */
	private async _restoreMessages(messages: readonly ICloudProjectMessage[]): Promise<readonly ICloudProjectMessage[]> {
		return Promise.all(messages.map(async message => {
			if (!message.content) {
				return message;
			}
			const key = `${message.id}:${message.content.digest}`;
			const cached = this._restoredMessages.get(key);
			if (cached) {
				return cached;
			}
			try {
				const restored = await this._options.backend.restoreMessage(this._options.sessionId, message);
				if (restored) {
					this._restoredMessages.set(key, restored);
					return restored;
				}
			} catch (error) {
				this._options.logService.warn(`[CloudProjects] Could not restore message ${message.id}`, error);
			}
			return { ...message, text: `${message.text}\n\n${localize('cloudProjects.chat.messageShortened', "_This message is shortened because its full text could not be loaded._")}` };
		}));
	}

	private async _loadOlder(): Promise<void> {
		const sessionId = this._options.sessionId;
		try {
			if (this._before) {
				const page = await this._options.backend.getHistoryPage(sessionId, this._before);
				if (!page) {
					throw new Error('The history page was invalid.');
				}
				this._older = mergeCloudProjectMessages(await this._restoreMessages(page.messages), this._older);
				this._before = page.before;
			} else if (this._predecessor && !this._visitedPredecessors.has(this._predecessor)) {
				const predecessorId = this._predecessor;
				this._visitedPredecessors.add(predecessorId);
				const predecessor = await this._options.backend.getSnapshot(predecessorId);
				this._older = mergeCloudProjectMessages(await this._restoreMessages(predecessor?.session.messages ?? []), this._older);
				this._before = predecessor?.history.before;
				this._predecessor = predecessor?.history.predecessor;
			}
			this._olderHistoryUnavailable.set(false, undefined);
		} catch (error) {
			this._options.logService.warn(`[CloudProjects] Could not read older history of ${sessionId}`, error);
			this._olderHistoryUnavailable.set(true, undefined);
		}
		this._recompute();
	}

	private _messages(): readonly ICloudProjectMessage[] {
		return mergeCloudProjectMessages(this._older, this._recent);
	}

	private _recompute(): void {
		const info = this._options.getCoordinatorInfo?.();
		this._state = deriveCloudProjectsChatState({
			coordinatorSessionId: this._options.sessionId,
			hold: info?.hold,
			projectStopped: info?.projectStopped,
			snapshot: this._snapshot,
			loadError: this._loadError,
		});

		const turns = groupCloudProjectMessagesIntoTurns(this._messages(), !!this._snapshot?.session.activeTurnId);
		const history = createCloudProjectsHistory(turns, {
			participant: this._options.participant,
			pendingInput: this._snapshot?.pendingInput,
			pendingPermission: this._snapshot?.pendingPermission,
		});
		const signature = JSON.stringify(history);
		if (signature !== this._historySignature) {
			const initial = this._historySignature === '';
			this._historySignature = signature;
			this._history = history;
			if (!initial) {
				this._onDidChangeHistory.fire(history);
			}
		}

		const hasMoreOlder = !!this._before || !!this._predecessor && !this._visitedPredecessors.has(this._predecessor);
		this._olderHistoryCursor.set(hasMoreOlder ? (this._before ?? this._predecessor) : undefined, undefined);
		this._isInputBlocked.set(!canSendInCloudProjectsChatState(this._state), undefined);
		this._updateStatus();
	}

	private _updateStatus(): void {
		const unsettled = this._options.outbox.getEntries(this._options.sessionId).find(entry => entry.status === 'unknownOutcome');
		if (unsettled) {
			this._historyStatus.set({
				kind: 'live',
				message: localize('cloudProjects.chat.status.unknownOutcome', "Your message may not have been sent: its outcome is unknown."),
				action: { label: localize('cloudProjects.chat.retry', "Retry"), run: () => this._retry(unsettled) },
			}, undefined);
			return;
		}
		this._historyStatus.set(this._describeState(), undefined);
	}

	private _describeState(): IChatSessionHistoryStatus | undefined {
		const state = this._state;
		switch (state.kind) {
			case 'signedOut':
				return { kind: 'live', message: localize('cloudProjects.chat.status.signedOut', "Sign in to GitHub in VS Code to see this conversation.") };
			case 'unavailable':
				return { kind: 'live', message: localize('cloudProjects.chat.status.unavailable', "This conversation is unavailable. It may have been deleted, or your account may no longer have access.") };
			case 'projectStopped':
				return { kind: 'live', message: localize('cloudProjects.chat.status.projectStopped', "This project is stopped. Start it to continue the conversation.") };
			case 'archived':
				return {
					kind: 'live',
					message: localize('cloudProjects.chat.status.archived', "This conversation is archived. Restore it to send a message."),
					action: { label: localize('cloudProjects.chat.restore', "Restore"), run: () => this._restore() },
				};
			case 'notStarted':
				return { kind: 'live', message: localize('cloudProjects.chat.status.notStarted', "The coordinator hasn't started yet. Sending a message starts it.") };
			case 'held':
				return {
					kind: 'live',
					message: state.resetAt
						? localize('cloudProjects.chat.status.heldUntil', "The coordinator is paused until your GitHub limit resets at {0}.", new Date(state.resetAt).toLocaleString())
						: localize('cloudProjects.chat.status.held', "The coordinator is paused until your GitHub limit resets."),
				};
			case 'failed':
				return {
					kind: 'live',
					message: state.error
						? localize('cloudProjects.chat.status.failedWithError', "The coordinator stopped working: {0}", state.error)
						: localize('cloudProjects.chat.status.failed', "The coordinator stopped working."),
					action: { label: localize('cloudProjects.chat.recover', "Recover…"), run: () => this._recover() },
				};
			case 'waitingForAnswer':
				return { kind: 'live', message: localize('cloudProjects.chat.status.waitingForAnswer', "The coordinator is waiting for your answer.") };
			case 'waitingForPermission':
				return { kind: 'live', message: localize('cloudProjects.chat.status.waitingForPermission', "The coordinator is waiting for your permission.") };
			case 'working':
				return { kind: 'live', isLoading: true, message: localize('cloudProjects.chat.status.working', "The coordinator is working…") };
			case 'ready':
				return undefined;
		}
	}

	private async _restore(): Promise<void> {
		await this._options.backend.restore(this._options.sessionId);
		await this._refresh();
	}

	private async _recover(): Promise<void> {
		const recovery = await this._options.backend.getRecovery(this._options.sessionId);
		const action = await this._options.pickRecovery(recovery);
		if (!action) {
			return;
		}
		// Only what the service allows runs, whatever the picker returned.
		if (action === 'fresh' && !recovery.canStartFresh || action === 'replacement' && !recovery.canReplace || action === 'reconnect' && !recovery.canReconnect) {
			return;
		}
		await this._options.backend.runRecovery(this._options.sessionId, action);
		await this._refresh();
	}

	private async _retry(entry: ICloudProjectsOutboxEntry): Promise<void> {
		await this._options.outbox.retry(entry.commandId);
		await this._refresh();
	}

	private _ensurePolling(): void {
		if (this._isDisposed || this._poller.isScheduled()) {
			return;
		}
		if (this._state.kind === 'working' || this._streamingSends > 0) {
			this._poller.schedule();
		}
	}

	/**
	 * Handles a request from the chat input: the only path that may start a
	 * sandbox. The command is stored before it is sent, and what comes back is
	 * reported honestly: stored is not delivered, and an unknown outcome is said so.
	 */
	async send(request: IChatAgentRequest, progress: (parts: IChatProgress[]) => void, token: CancellationToken): Promise<IChatAgentResult> {
		if (!canSendInCloudProjectsChatState(this._state)) {
			return { errorDetails: { message: this._describeState()?.message ?? localize('cloudProjects.chat.cannotSend', "This conversation can't receive messages right now."), isExpectedError: true } };
		}

		const permissionAnswer = this._getPermissionAnswer(request);
		let kind: CloudProjectsCommandKind;
		let payload: Record<string, unknown>;
		if (permissionAnswer) {
			kind = CloudProjectsCommandKind.PermissionResponse;
			payload = { permissionId: permissionAnswer.permissionId, allow: permissionAnswer.allow };
		} else if (this._state.kind === 'waitingForAnswer') {
			const input = this._state.input;
			const answer = request.message.trim();
			if (!input.allowFreeform && !input.choices.includes(answer)) {
				return { errorDetails: { message: localize('cloudProjects.chat.chooseAnAnswer', "Reply with one of the choices: {0}", input.choices.join(', ')), isExpectedError: true } };
			}
			kind = CloudProjectsCommandKind.AnswerQuestion;
			payload = { inputId: input.id, answer };
		} else {
			const attachments = await this._uploadAttachments(request);
			if (typeof attachments === 'string') {
				return { errorDetails: { message: attachments, isExpectedError: true } };
			}
			kind = CloudProjectsCommandKind.Send;
			payload = { text: request.message, ...(attachments.length ? { attachments } : {}) };
		}

		const baseline = new Set(this._messages().map(message => message.id));
		const entry = await this._options.outbox.submit(this._options.sessionId, kind, payload);
		if (entry.failure) {
			return { errorDetails: { message: describeFailure(entry.failure), isExpectedError: true } };
		}
		return this._follow(baseline, progress, token);
	}

	private _getPermissionAnswer(request: IChatAgentRequest): { permissionId: string; allow: boolean } | undefined {
		const accepted = request.acceptedConfirmationData?.find(isCloudProjectsPermissionConfirmationData);
		if (accepted) {
			return { permissionId: accepted.permissionId, allow: true };
		}
		const rejected = request.rejectedConfirmationData?.find(isCloudProjectsPermissionConfirmationData);
		return rejected ? { permissionId: rejected.permissionId, allow: false } : undefined;
	}

	/** Uploads pasted images; returns their identifiers, or the reason they can't be sent. */
	private async _uploadAttachments(request: IChatAgentRequest): Promise<readonly string[] | string> {
		const images = request.variables.variables.filter(isImageVariableEntry).flatMap(entry => entry.value instanceof Uint8Array ? [{ data: entry.value, mimeType: entry.mimeType ?? 'image/png' }] : []);
		if (!images.length) {
			return [];
		}
		const problem = validateCloudProjectsAttachments(images.map(image => image.data.byteLength));
		if (problem === 'tooMany') {
			return localize('cloudProjects.chat.tooManyImages', "A message can include at most 4 images.");
		}
		if (problem === 'tooLarge') {
			return localize('cloudProjects.chat.imagesTooLarge', "The images in a message can be at most 5 MiB in total.");
		}
		try {
			const ids: string[] = [];
			for (const image of images) {
				ids.push(await this._options.backend.uploadAttachment(image.mimeType, image.data));
			}
			return ids;
		} catch (error) {
			return describeFailure(classifyCloudProjectsSendFailure(error));
		}
	}

	/** Streams what the coordinator does after a send by polling, until its turn ends or the user cancels. */
	private async _follow(baseline: ReadonlySet<string>, progress: (parts: IChatProgress[]) => void, token: CancellationToken): Promise<IChatAgentResult> {
		const shownText = new Map<string, string>();
		const shownTools = new Map<string, string>();
		const startedAt = Date.now();
		let sawActivity = false;
		this._streamingSends++;
		try {
			while (!token.isCancellationRequested && !this._isDisposed) {
				await this._refresh();
				const fresh = this._recent.filter(message => !baseline.has(message.id) && message.role !== 'user' && !message.quiet);
				const parts: IChatProgress[] = [];
				for (const turn of groupCloudProjectMessagesIntoTurns(fresh, false)) {
					for (const part of turn.response) {
						if (part.kind === 'text') {
							const { delta, rewritten } = getCloudProjectsStreamedDelta(shownText.get(part.messageId) ?? '', part.text);
							if (!rewritten && delta) {
								shownText.set(part.messageId, part.text);
								parts.push({ kind: 'markdownContent', content: createCloudProjectsMarkdown(delta) });
							}
						} else if (part.kind === 'tool') {
							parts.push(...getCloudProjectsToolProgress(shownTools, part.tool));
						}
					}
				}
				if (parts.length) {
					progress(parts);
				}
				const state = this._state;
				sawActivity ||= fresh.length > 0 || state.kind === 'working';
				if (state.kind !== 'working' && (sawActivity || state.kind !== 'ready' && state.kind !== 'notStarted')) {
					break;
				}
				if (!sawActivity && Date.now() - startedAt > noActivityTimeoutMs) {
					break;
				}
				await timeout(streamPollIntervalMs, token).catch(() => undefined);
			}
		} finally {
			this._streamingSends--;
		}

		if (token.isCancellationRequested && !this._isDisposed) {
			// Stopping a turn is a command like any other; whether it took effect shows in the next read.
			await this._options.outbox.submit(this._options.sessionId, CloudProjectsCommandKind.Cancel, {});
		}
		// Whatever was streamed is replaced by the recorded transcript.
		await this._refresh();
		return {};
	}

	/** Chooses the model for later turns. The service refuses while a turn runs. */
	async setModel(modelId: string, settings: { readonly reasoningEffort?: string; readonly autoTier?: string } = {}): Promise<CloudProjectsSendFailure | undefined> {
		const entry = await this._options.outbox.submit(this._options.sessionId, CloudProjectsCommandKind.SetModel, createCloudProjectsModelPayload(modelId, settings));
		return entry.failure;
	}

	override dispose(): void {
		if (!this._isDisposed) {
			this._isDisposed = true;
			this._onWillDispose.fire();
		}
		super.dispose();
	}
}
