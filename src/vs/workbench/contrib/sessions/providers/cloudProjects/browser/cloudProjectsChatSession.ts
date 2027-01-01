/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { timeout, RunOnceScheduler } from '../../../../../../base/common/async.js';
import { CancellationToken } from '../../../../../../base/common/cancellation.js';
import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable, toDisposable } from '../../../../../../base/common/lifecycle.js';
import { IObservable, observableValue } from '../../../../../../base/common/observable.js';
import { addDisposableListener } from '../../../../../../base/browser/dom.js';
import { mainWindow } from '../../../../../../base/browser/window.js';
import { URI } from '../../../../../../base/common/uri.js';
import { localize } from '../../../../../../nls.js';
import { ILogService } from '../../../../../../platform/log/common/log.js';
import { IChatSessionHistoryStatus } from '../../../../../../platform/chat/common/chatSessionHistory.js';
import { isImageVariableEntry } from '../../../../chat/common/attachments/chatVariableEntries.js';
import { IChatAgentRequest, IChatAgentResult } from '../../../../chat/common/participants/chatAgents.js';
import { IChatProgress } from '../../../../chat/common/chatService/chatService.js';
import { IChatSession, IChatSessionHistoryItem } from '../../../../chat/common/chatSessionsService.js';
import { ICloudProjectMessage } from '../common/cloudProjects.js';
import { CloudProjectsApiError } from '../common/cloudProjectsApiError.js';
import { CloudProjectsRecoveryAction, ICloudProjectsChatBackend } from '../common/cloudProjectsChatApi.js';
import { CloudProjectsImageError, reencodeCloudProjectsImage } from './cloudProjectsImageEncoder.js';
import { CloudProjectsImageProblem, checkCloudProjectsImageTypes, CLOUD_PROJECTS_UPLOAD_CONTENT_TYPE } from '../common/cloudProjectsImages.js';
import { CloudProjectsRefusalAutonomy } from '../common/cloudProjectsAutonomy.js';
import { CloudProjectsRefusalReason, parseCloudProjectsRefusal } from '../common/cloudProjectsToolCards.js';
import { presentCloudProjectsTranscript } from '../common/cloudProjectsChatVisibility.js';
import {
	canChangeCloudProjectsModel,
	canSendInCloudProjectsChatState,
	CLOUD_PROJECTS_MAX_MESSAGE_BYTES,
	isCloudProjectsMessageTooLong,
	classifyCloudProjectsSendFailure,
	CloudProjectsChatState,
	CloudProjectsChatTurnPart,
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
	CLOUD_PROJECTS_MAX_ATTACHMENTS,
	mayCloudProjectsSendHaveBeenDelivered,
	shouldRestoreCloudProjectsDraft,
} from '../common/cloudProjectsChat.js';
import {
	createCloudProjectsHistory,
	createCloudProjectsMarkdown,
	getCloudProjectsToolProgress,
	isCloudProjectsPermissionConfirmationData,
	isCloudProjectsQuestionConfirmationData,
	separateCloudProjectsMessages,
} from '../common/cloudProjectsChatHistory.js';
import type { ICloudProjectsTabVisibility } from './cloudProjectsChatTabVisibility.js';
import { CloudProjectsMessageRestorer, getCloudProjectsPollDelay } from '../common/cloudProjectsChatPolling.js';
import { CloudProjectsNeedsYou } from '../common/cloudProjectsNeedsYou.js';
import { CloudProjectsOutbox, ICloudProjectsOutboxEntry } from '../common/cloudProjectsOutbox.js';

/** The effective autonomy is read again at most this often while a refusal notice is shown. */
const autonomyReadIntervalMs = 60_000;
/** Reads come every 3 seconds while a turn runs and every 4 seconds otherwise, backing off to 120 seconds when they fail. */
const activePollIntervalMs = 3000;
const idlePollIntervalMs = 4000;
const maxPollIntervalMs = 120_000;
const streamPollIntervalMs = 3000;
/** How long a send waits for the coordinator to show any activity before it leaves the rest to ordinary polling. */
const noActivityTimeoutMs = 90_000;

/** What the project's own listing knows about its coordinator, which the conversation itself does not carry. */
export interface ICloudProjectsCoordinatorInfo {
	readonly hold?: { readonly resetAt?: string };
	readonly projectStopped?: boolean;
	readonly projectName?: string;
}

const projectGoneRetryMs = 30_000;
const maxAutoLoadedOlderPages = 3;

/** Why the project of a conversation can no longer be read. */
export type CloudProjectsProjectGoneReason = 'deleted' | 'notShared';

export interface ICloudProjectsChatSessionOptions {
	readonly sessionResource: URI;
	readonly sessionId: string;
	readonly participant: string;
	/** The participant of a worker's conversation, when it differs. */
	readonly workerParticipant?: string;
	readonly backend: ICloudProjectsChatBackend;
	readonly outbox: CloudProjectsOutbox;
	/** Called when the service replaced the coordinator, so the project should be read again for the new one. */
	readonly onCoordinatorReplaced?: () => void;
	/** Whether images may be attached; a chat that doesn't offer them refuses a message that carries one. */
	readonly acceptsImages?: boolean;
	/** Puts a refused request's text and images back in the chat input. */
	readonly restoreDraft?: (request: IChatAgentRequest) => void;
	/** Reads the project's effective autonomy; `undefined` when it can't be read. */
	readonly readEffectiveAutonomy?: () => Promise<string | undefined>;
	/** Opens the project's settings, where its autonomy can be raised. */
	readonly openProjectSettings?: () => Promise<void>;
	/** Whether this conversation is a worker's rather than a coordinator's, for sessions whose own record isn't read yet. */
	readonly isWorker?: () => boolean;
	readonly getCoordinatorInfo?: () => ICloudProjectsCoordinatorInfo | undefined;
	/** Says why the project of an unavailable conversation is gone, or `undefined` when that isn't known. A failed read must answer `undefined`. */
	readonly checkProjectGone?: () => Promise<CloudProjectsProjectGoneReason | undefined>;
	/** Closes this conversation's view. */
	readonly close?: () => void;
	/** Lets the user choose how a failed coordinator recovers; `undefined` when they decline. */
	readonly pickRecovery: (recovery: ICloudProjectRecovery, isWorker: boolean) => Promise<CloudProjectsRecoveryAction | undefined>;
	/** Counts what waits on the person in this project; shown as an entry when nothing more urgent is. */
	readonly needsYou?: CloudProjectsNeedsYou;
	readonly logService: ILogService;
	/** How often to read while a turn runs and while idle; a conversation with its own cadence sets both. */
	readonly pollIntervalsMs?: { readonly active: number; readonly idle: number };
	/** Whether this conversation's tab is showing. Without it the conversation counts as visible. */
	readonly tabVisibility?: ICloudProjectsTabVisibility;
}

function describeImageProblem(problem: CloudProjectsImageProblem): string {
	switch (problem) {
		case 'tooMany':
			return localize('cloudProjects.chat.tooManyImages', "A message can include at most 4 images.");
		case 'tooLarge':
			return localize('cloudProjects.chat.imagesTooLarge', "The images in a message are too large to send, even after shrinking them.");
		case 'wrongType':
			return localize('cloudProjects.chat.imageWrongType', "Only PNG, JPEG, GIF, WebP and BMP images can be attached.");
		case 'unreadable':
			return localize('cloudProjects.chat.imageUnreadable', "An image could not be read.");
	}
}

/** What a refusal code means for the user; codes not listed fall back to the service's own text. */
function rejectionReason(code: string, isWorker: boolean): string | undefined {
	switch (code) {
		case 'no_active_turn':
			return localize('cloudProjects.chat.noActiveTurn', "There is no turn running to stop.");
		case 'command_conflict':
			return localize('cloudProjects.chat.commandConflict', "That request conflicts with an earlier one. Reload the conversation and try again.");
		case 'session_superseded':
			return isWorker
				? localize('cloudProjects.chat.worker.sessionSuperseded', "This worker was replaced by a new one. Reopen the project to continue.")
				: localize('cloudProjects.chat.sessionSuperseded', "This coordinator was replaced by a new one. Reopen the project to continue.");
		case 'agent_stopped':
			return isWorker
				? localize('cloudProjects.chat.worker.agentStopped', "This worker has stopped. Recover it to continue.")
				: localize('cloudProjects.chat.agentStopped', "The coordinator has stopped. Recover it to continue.");
		case 'project_stopped':
			return localize('cloudProjects.chat.projectStoppedFailure', "This project is stopped. Resume it to send messages.");
		case 'queue_full':
			return isWorker
				? localize('cloudProjects.chat.worker.queueFull', "Too many messages are waiting for this worker. Try again once it has caught up.")
				: localize('cloudProjects.chat.queueFull', "Too many messages are waiting for the coordinator. Try again once it has caught up.");
		case 'rate_limited':
			return localize('cloudProjects.chat.rateLimited', "You are sending too fast. Try again in a moment.");
		case 'chat_starting':
			return localize('cloudProjects.chat.chatStarting', "The conversation is still starting. Try again in a few seconds.");
		case 'chat_ended':
			return localize('cloudProjects.chat.chatEnded', "This conversation has ended.");
		case 'chat_repositories_changed':
			return localize('cloudProjects.chat.chatRepositoriesChanged', "This conversation closed because the project's repositories changed.");
		case 'thread_not_active':
			return localize('cloudProjects.chat.threadNotActive', "The conversation isn't active, so the message wasn't sent.");
		case 'thread_full':
			return localize('cloudProjects.chat.threadFull', "This conversation is full and can't take more messages.");
		case 'thread_busy':
			return localize('cloudProjects.chat.threadBusy', "The conversation is busy. Try again in a moment.");
		case 'session_unavailable':
			return localize('cloudProjects.chat.sessionUnavailable', "The conversation isn't available right now. Try again in a moment.");
		case 'multiplayer_not_enabled':
			return localize('cloudProjects.chat.multiplayerNotEnabled', "Sharing isn't turned on for this project.");
		case 'write_access_required':
			return localize('cloudProjects.chat.writeAccessRequired', "You need write access to the project's repositories to send messages.");
		case 'creator_only':
			return localize('cloudProjects.chat.creatorOnly', "Only the person who started this conversation can do that.");
		case 'shared_projects_unavailable':
			return localize('cloudProjects.chat.sharedUnavailable', "Shared projects aren't available.");
		default:
			return undefined;
	}
}

export function describeFailure(failure: CloudProjectsSendFailure, isWorker = false): string {
	switch (failure.kind) {
		case 'unknownOutcome':
			return localize('cloudProjects.chat.unknownOutcome', "It is not known whether your message was sent. Check the conversation, then retry to send it again.");
		case 'turnActive':
			return isWorker
				? localize('cloudProjects.chat.worker.turnActive', "This worker is busy with a turn. Try again in a moment.")
				: localize('cloudProjects.chat.turnActive', "The coordinator is busy with a turn. Try again in a moment.");
		case 'sessionNotReady':
			return isWorker
				? localize('cloudProjects.chat.worker.sessionNotReady', "This worker isn't ready yet, so your message has not been sent. It is sent again automatically for a few minutes; after that you can retry or edit it.")
				: localize('cloudProjects.chat.sessionNotReady', "The coordinator isn't ready yet, so your message has not been sent. It is sent again automatically for a few minutes; after that you can retry or edit it.");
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
			return isWorker
				? localize('cloudProjects.chat.worker.sessionStopped', "This worker has stopped, so it can't continue.")
				: localize('cloudProjects.chat.sessionStopped', "The coordinator has stopped. It needs a new worker before it can continue.");
		case 'rejected':
			return rejectionReason(failure.code, isWorker) ?? (failure.message || localize('cloudProjects.chat.rejected', "The message was not accepted."));
	}
}

function getClosedMessage(reason: 'ended' | 'repositoriesChanged' | 'readOnly'): string {
	switch (reason) {
		case 'ended':
			return localize('cloudProjects.chat.status.closedEnded', "This conversation has ended.");
		case 'repositoriesChanged':
			return localize('cloudProjects.chat.status.closedRepositoriesChanged', "This conversation closed because the project's repositories changed.");
		default:
			return localize('cloudProjects.chat.status.readOnly', "You can read this conversation but not send messages to it.");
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

	private readonly _onDidChangeIsWorker = this._register(new Emitter<void>());
	/** Fires when a read showed that this is a worker's conversation, or a coordinator's, contrary to what was assumed before. */
	readonly onDidChangeIsWorker: Event<void> = this._onDidChangeIsWorker.event;

	get modelSelection(): ICloudProjectModelSelection | undefined { return this._snapshot?.modelSelection; }
	get modelConfig(): ICloudProjectModelConfig | undefined { return this._snapshot?.modelConfig; }
	get sessionStatus(): string | undefined { return this._snapshot?.session.status; }

	/** What the model pickers show; the chat surface only offers a picker for an option the session has set. */
	options: ReadonlyMap<string, string> | undefined;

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
	private _autoLoadedPages = 0;
	private _predecessor: string | undefined;
	private readonly _visitedPredecessors = new Set<string>();
	private readonly _restorer = new CloudProjectsMessageRestorer(message => this._options.backend.restoreMessage(this._options.sessionId, message), Date.now, error => this._options.logService.warn(`[CloudProjects] Could not restore a shortened message of ${this._options.sessionId}`, error));
	private _streamingSends = 0;
	private _refreshing: Promise<void> | undefined;
	private _isDisposed = false;
	private _projectGone: CloudProjectsProjectGoneReason | undefined;
	private _checkingProjectGone = false;
	private _projectGoneCheckedAt: number | undefined;

	private _pollFailures = 0;
	private _retryAfterMs: number | undefined;
	private readonly _refusalAutonomy = new CloudProjectsRefusalAutonomy();
	private _refusalKey: string | undefined;
	private _autonomyReadAt = 0;
	private _isReadingAutonomy = false;
	private readonly _poller = this._register(new RunOnceScheduler(() => void this._refresh(), activePollIntervalMs));

	constructor(private readonly _options: ICloudProjectsChatSessionOptions) {
		super();
		// Polling stops while the window is hidden and picks up again, with a read, when it is shown.
		this._register(addDisposableListener(mainWindow.document, 'visibilitychange', () => {
			if (!mainWindow.document.hidden && this._isTabVisible()) {
				void this._refresh();
			}
		}));
		// A hidden conversation has nothing to show, so it reads again when its tab is shown instead.
		this._register(addDisposableListener(mainWindow, 'focus', () => {
			if (this._isTabVisible()) {
				void this._refresh();
			}
		}));
		if (this._options.tabVisibility) {
			this._register(this._options.tabVisibility);
			this._register(this._options.tabVisibility.onDidChange(() => {
				if (this._isTabVisible()) {
					// A slow timer of a hidden chat must not hold up the normal cadence.
					this._poller.cancel();
					void this._refresh();
				} else if (!this._isWorking()) {
					this._poller.cancel();
				}
			}));
		}
		this._register(toDisposable(() => this._poller.cancel()));
		if (this._options.needsYou) {
			this._register(this._options.needsYou);
			this._register(this._options.needsYou.onDidChange(() => this._updateStatus()));
		}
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
			this._pollFailures = 0;
			this._retryAfterMs = undefined;
			if (snapshot) {
				await this._applySnapshot(snapshot);
				await this._loadOlderWhileNothingShows();
			}
		} catch (error) {
			this._loadError = error;
			this._pollFailures++;
			this._retryAfterMs = error instanceof CloudProjectsApiError ? error.retryAfterMs : undefined;
			if (error instanceof CloudProjectsApiError && error.code === 'invalid_history_cursor') {
				// A cursor that is no longer valid means the loaded older pages can't be continued; start from the newest window.
				this._resetHistory();
			}
			this._options.logService.warn(`[CloudProjects] Could not read conversation ${this._options.sessionId}`, error);
		}
		if (this._isDisposed) {
			return;
		}
		this._recompute();
		this._ensurePolling();
	}

	/** A newest page whose messages are all hidden would show the empty welcome page, so a few older pages are read to find something to show. */
	private async _loadOlderWhileNothingShows(): Promise<void> {
		while (this._autoLoadedPages < maxAutoLoadedOlderPages && !this._isDisposed
			&& (this._before || this._predecessor && !this._visitedPredecessors.has(this._predecessor))
			&& !this._messages().some(message => !message.quiet)) {
			this._autoLoadedPages++;
			await this._loadOlder();
			if (this._olderHistoryUnavailable.get()) {
				return;
			}
		}
	}

	private _resetHistory(): void {
		this._older = [];
		this._autoLoadedPages = 0;
		this._restorer.clear();
		this._visitedPredecessors.clear();
		this._before = undefined;
		this._historyInfo = undefined;
	}

	private async _applySnapshot(snapshot: ICloudProjectChatSnapshot): Promise<void> {
		if (didCloudProjectHistoryReset(this._historyInfo, snapshot.history)) {
			this._resetHistory();
		}
		if (!this._historyInfo || this._older.length === 0) {
			this._before = snapshot.history.before;
			this._predecessor = snapshot.history.predecessor;
		}
		this._historyInfo = snapshot.history;
		const modelsChanged = JSON.stringify([this._snapshot?.modelSelection, this._snapshot?.modelConfig]) !== JSON.stringify([snapshot.modelSelection, snapshot.modelConfig]);
		const wasWorker = this.isWorker;
		this._snapshot = snapshot;
		if (modelsChanged) {
			this._onDidChangeModels.fire();
		}
		if (wasWorker !== this.isWorker) {
			this._onDidChangeIsWorker.fire();
		}
		this._title = snapshot.session.title;
		this._recent = await this._restoreMessages(snapshot.session.messages);
	}

	/** Shortened messages are rebuilt from verified slices; one that fails keeps its shortened text. */
	private async _restoreMessages(messages: readonly ICloudProjectMessage[]): Promise<readonly ICloudProjectMessage[]> {
		return Promise.all(messages.map(async message => await this._restorer.restore(message) ?? this._shortened(message)));
	}

	private _shortened(message: ICloudProjectMessage): ICloudProjectMessage {
		return { ...message, text: `${message.text}\n\n${localize('cloudProjects.chat.messageShortened', "_This message is shortened because its full text could not be loaded._")}` };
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
			if (error instanceof CloudProjectsApiError && error.code === 'invalid_history_cursor') {
				this._resetHistory();
				void this._refresh();
			}
			this._options.logService.warn(`[CloudProjects] Could not read older history of ${sessionId}`, error);
			this._olderHistoryUnavailable.set(true, undefined);
		}
		this._recompute();
	}

	/** The transcript as the person should see it: what they didn't write is left out. */
	private _messages(): readonly ICloudProjectMessage[] {
		return presentCloudProjectsTranscript(mergeCloudProjectMessages(this._older, this._recent), { isStartOfHistory: !this._before && !this._predecessor });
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
			participant: this.isWorker ? this._options.workerParticipant ?? this._options.participant : this._options.participant,
			context: { projectName: info?.projectName, coordinatorSessionId: this._options.sessionId },
			pendingInput: this._snapshot?.pendingInput,
			pendingPermission: this._snapshot?.pendingPermission,
			isWorker: this.isWorker,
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
		this._checkProjectGone();
		this._options.needsYou?.refresh();
		this._updateStatus();
	}

	/** An unavailable conversation reads its project when it becomes unavailable, and again at most every 30 s while that stays unanswered, to learn whether it was deleted or is no longer shared. */
	private _checkProjectGone(): void {
		if (this._state.kind !== 'unavailable') {
			this._projectGone = undefined;
			this._projectGoneCheckedAt = undefined;
			return;
		}
		const now = Date.now();
		if (this._projectGone || this._checkingProjectGone || !this._options.checkProjectGone || this._projectGoneCheckedAt !== undefined && now - this._projectGoneCheckedAt < projectGoneRetryMs) {
			return;
		}
		this._projectGoneCheckedAt = now;
		this._checkingProjectGone = true;
		this._options.checkProjectGone().then(reason => {
			this._checkingProjectGone = false;
			if (reason && !this._isDisposed && this._state.kind === 'unavailable') {
				this._projectGone = reason;
				this._updateStatus();
			}
		}, () => { this._checkingProjectGone = false; });
	}

	private _updateStatus(): void {
		const entries = this._options.outbox.getEntries(this._options.sessionId);
		const unsettled = entries.find(entry => entry.status === 'unknownOutcome');
		if (unsettled) {
			this._setStatus({
				kind: 'live',
				message: localize('cloudProjects.chat.status.unknownOutcome', "Your message may not have been sent: its outcome is unknown. Checking with the service…"),
				action: { label: localize('cloudProjects.chat.retry', "Retry"), run: () => this._retry(unsettled) },
			});
			return;
		}
		const abandoned = entries.find(entry => entry.status === 'abandoned');
		if (abandoned) {
			this._setStatus({
				kind: 'live',
				message: localize('cloudProjects.chat.status.abandoned', "Your message may not have been sent, and its outcome could not be confirmed."),
				action: { label: localize('cloudProjects.chat.dismiss', "Dismiss"), run: async () => this._options.outbox.discard(abandoned.commandId) },
			});
			return;
		}
		const failed = entries.find(entry => entry.status === 'failed' && entry.failure && entry.kind === CloudProjectsCommandKind.Send);
		if (failed?.failure) {
			this._setStatus({
				kind: 'live',
				message: localize('cloudProjects.chat.status.sendFailed', "Your message was not sent. {0}", describeFailure(failed.failure, this.isWorker)),
				action: { label: localize('cloudProjects.chat.retry', "Retry"), run: () => this._retry(failed) },
			});
			return;
		}
		this._setStatus(this._describeState() ?? this._describeRefusal() ?? this._options.needsYou?.describe());
	}

	/** What the chat says about itself is shown above the input of a chat that can be written to, not only in a read-only one. */
	private _setStatus(status: IChatSessionHistoryStatus | undefined): void {
		this._historyStatus.set(status && { ...status, alwaysShown: true }, undefined);
	}

	/** Tells the person when the coordinator's latest turn was refused for lack of autonomy. It goes away with the next turn. */
	private _describeRefusal(): IChatSessionHistoryStatus | undefined {
		const messages = this._messages();
		let reason: CloudProjectsRefusalReason | undefined;
		let key: string | undefined;
		for (let i = messages.length - 1; i >= 0 && messages[i].role !== 'user'; i--) {
			for (const tool of messages[i].tools) {
				const found = parseCloudProjectsRefusal(tool);
				if (found && !reason) {
					reason = found;
					key = `${messages[i].id}:${tool.id}`;
				}
			}
		}
		if (key !== this._refusalKey) {
			this._refusalKey = key;
			this._autonomyReadAt = 0;
			this._refusalAutonomy.observe(key, undefined);
		}
		if (!reason) {
			return undefined;
		}
		this._readAutonomy();
		if (this._refusalAutonomy.raised) {
			return undefined;
		}
		const openSettings = this._options.openProjectSettings;
		return {
			kind: 'live',
			message: reason === 'merge'
				? localize('cloudProjects.chat.notice.merge', "Merging needs more autonomy.")
				: localize('cloudProjects.chat.notice.autonomy', "The agent asked for more autonomy."),
			action: openSettings ? { label: localize('cloudProjects.chat.openProjectSettings', "Open Project Settings"), run: openSettings } : undefined,
		};
	}

	/** Reads the effective level when the chat opens and then at most once a minute while the notice is up, not on every render. */
	private _readAutonomy(): void {
		const read = this._options.readEffectiveAutonomy;
		const now = Date.now();
		if (!read || this._isReadingAutonomy || now - this._autonomyReadAt < autonomyReadIntervalMs) {
			return;
		}
		this._isReadingAutonomy = true;
		this._autonomyReadAt = now;
		const key = this._refusalKey;
		read().catch(() => undefined).then(level => {
			this._isReadingAutonomy = false;
			if (this._isDisposed || key !== this._refusalKey) {
				return;
			}
			const wasRaised = this._refusalAutonomy.raised;
			this._refusalAutonomy.observe(key, level);
			if (wasRaised !== this._refusalAutonomy.raised) {
				this._updateStatus();
			}
		});
	}

	/** A worker's conversation has a parent session; a coordinator's has none. The ownership fallback applies only before a snapshot has been read. */
	get isWorker(): boolean {
		return this._snapshot ? !!this._snapshot.session.parentSessionId : !!this._options.isWorker?.();
	}

	private _describeState(): IChatSessionHistoryStatus | undefined {
		const state = this._state;
		const worker = this.isWorker;
		switch (state.kind) {
			case 'signedOut':
				return { kind: 'live', message: localize('cloudProjects.chat.status.signedOut', "Sign in to GitHub in VS Code to see this conversation.") };
			case 'unavailable':
				if (this._projectGone) {
					const close = this._options.close;
					return {
						kind: 'live',
						message: this._projectGone === 'deleted'
							? localize('cloudProjects.chat.status.projectDeleted', "This project was deleted.")
							: localize('cloudProjects.chat.status.projectNotShared', "This project isn't shared anymore."),
						action: close ? { label: localize('cloudProjects.chat.close', "Close"), run: async () => close() } : undefined,
					};
				}
				return { kind: 'live', message: localize('cloudProjects.chat.status.unavailable', "This conversation is unavailable. It may have been deleted, or your account may no longer have access.") };
			case 'projectStopped':
				return { kind: 'live', message: localize('cloudProjects.chat.status.projectStopped', "This project is stopped. Start it to continue the conversation.") };
			case 'archived':
				return {
					kind: 'live',
					message: localize('cloudProjects.chat.status.archived', "This conversation is archived. Restore it to send a message."),
					action: { label: localize('cloudProjects.chat.restore', "Restore"), run: () => this._restore() },
				};
			case 'closed':
				return { kind: 'live', message: getClosedMessage(state.reason) };
			case 'connecting':
				return {
					kind: 'live', isLoading: true, message: worker
						? localize('cloudProjects.chat.worker.status.connecting', "This worker is starting. Messages are held until it is ready.")
						: localize('cloudProjects.chat.status.connecting', "The coordinator is starting. Messages are held until it is ready.")
				};
			case 'notStarted':
				return {
					kind: 'live', message: worker
						? localize('cloudProjects.chat.worker.status.notStarted', "This worker hasn't started yet. Sending a message starts it.")
						: localize('cloudProjects.chat.status.notStarted', "The coordinator hasn't started yet. Sending a message starts it.")
				};
			case 'held':
				return {
					kind: 'live',
					message: state.resetAt
						? (worker
							? localize('cloudProjects.chat.worker.status.heldUntil', "This worker is paused until your GitHub limit resets at {0}.", new Date(state.resetAt).toLocaleString())
							: localize('cloudProjects.chat.status.heldUntil', "The coordinator is paused until your GitHub limit resets at {0}.", new Date(state.resetAt).toLocaleString()))
						: (worker
							? localize('cloudProjects.chat.worker.status.held', "This worker is paused until your GitHub limit resets.")
							: localize('cloudProjects.chat.status.held', "The coordinator is paused until your GitHub limit resets.")),
				};
			case 'failed':
				return {
					kind: 'live',
					message: state.error
						? (worker
							? localize('cloudProjects.chat.worker.status.failedWithError', "This worker stopped working: {0}", state.error)
							: localize('cloudProjects.chat.status.failedWithError', "The coordinator stopped working: {0}", state.error))
						: (worker
							? localize('cloudProjects.chat.worker.status.failed', "This worker stopped working.")
							: localize('cloudProjects.chat.status.failed', "The coordinator stopped working.")),
					action: { label: localize('cloudProjects.chat.recover', "Recover…"), run: () => this._recover() },
				};
			case 'waitingForAnswer':
				return {
					kind: 'live', message: worker
						? localize('cloudProjects.chat.worker.status.waitingForAnswer', "This worker is waiting for your answer.")
						: localize('cloudProjects.chat.status.waitingForAnswer', "The coordinator is waiting for your answer.")
				};
			case 'waitingForPermission':
				return {
					kind: 'live', message: worker
						? localize('cloudProjects.chat.worker.status.waitingForPermission', "This worker is waiting for your permission.")
						: localize('cloudProjects.chat.status.waitingForPermission', "The coordinator is waiting for your permission.")
				};
			case 'working':
				return {
					kind: 'live', isLoading: true, message: worker
						? localize('cloudProjects.chat.worker.status.working', "This worker is working…")
						: localize('cloudProjects.chat.status.working', "The coordinator is working…")
				};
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
		const action = await this._options.pickRecovery(recovery, this.isWorker);
		if (!action) {
			return;
		}
		// Only what the service allows runs, whatever the picker returned.
		if (action === 'fresh' && !recovery.canStartFresh || action === 'replacement' && !recovery.canReplace || action === 'reconnect' && !recovery.canReconnect) {
			return;
		}
		await this._options.backend.runRecovery(this._options.sessionId, action);
		try {
			const ready = await this._options.backend.ensureReady(this._options.sessionId);
			if (ready.replaced) {
				this._options.onCoordinatorReplaced?.();
			}
		} catch (error) {
			this._options.logService.warn(`[CloudProjects] Could not confirm that ${this._options.sessionId} is ready`, error);
		}
		await this._refresh();
	}

	private async _retry(entry: ICloudProjectsOutboxEntry): Promise<void> {
		await this._options.outbox.retry(entry.commandId);
		await this._refresh();
	}

	private _isTabVisible(): boolean {
		return this._options.tabVisibility?.isVisible() ?? true;
	}

	private _isWorking(): boolean {
		return this._state.kind === 'working' || this._streamingSends > 0;
	}

	private _ensurePolling(): void {
		if (this._isDisposed || this._poller.isScheduled()) {
			return;
		}
		const delay = getCloudProjectsPollDelay({
			isWorking: this._isWorking(),
			windowHidden: mainWindow.document.hidden,
			windowFocused: mainWindow.document.hasFocus(),
			tabVisible: this._isTabVisible(),
			activeIntervalMs: this._options.pollIntervalsMs?.active ?? activePollIntervalMs,
			idleIntervalMs: this._options.pollIntervalsMs?.idle ?? idlePollIntervalMs,
			maxIntervalMs: maxPollIntervalMs,
			failures: this._pollFailures,
			retryAfterMs: this._retryAfterMs,
		});
		if (delay !== undefined) {
			this._poller.schedule(delay);
		}
	}

	/**
	 * Handles a request from the chat input: the only path that may start a
	 * sandbox. The command is stored before it is sent, and what comes back is
	 * reported honestly: stored is not delivered, and an unknown outcome is said so.
	 */
	async send(request: IChatAgentRequest, progress: (parts: IChatProgress[]) => void, token: CancellationToken): Promise<IChatAgentResult> {
		const { result, mayHaveBeenSent } = await this._send(request, progress, token);
		// A refused message goes back to the input with its images; one whose outcome is unknown does not, as it may have been sent.
		if (shouldRestoreCloudProjectsDraft(!!result.errorDetails, mayHaveBeenSent, !!this._getConfirmationAnswer(request))) {
			this._options.restoreDraft?.(request);
		}
		return result;
	}

	/** The result of one send, with whether that send's command may have reached the service. */
	private async _send(request: IChatAgentRequest, progress: (parts: IChatProgress[]) => void, token: CancellationToken): Promise<{ readonly result: IChatAgentResult; readonly mayHaveBeenSent: boolean }> {
		if (!canSendInCloudProjectsChatState(this._state)) {
			return { result: { errorDetails: { message: this._describeState()?.message ?? localize('cloudProjects.chat.cannotSend', "This conversation can't receive messages right now."), isExpectedError: true } }, mayHaveBeenSent: false };
		}

		const response = this._getConfirmationAnswer(request);
		let kind: CloudProjectsCommandKind;
		let payload: Record<string, unknown>;
		if (response?.kind === 'permission') {
			const pending = this._snapshot?.pendingPermission;
			if (response.approved && pending?.id === response.requestId && pending.descriptionShortened) {
				return { result: { errorDetails: { message: localize('cloudProjects.chat.permissionShortenedRefusal', "This request was shortened, so it can't be allowed here. You can still deny it."), isExpectedError: true } }, mayHaveBeenSent: false };
			}
			kind = CloudProjectsCommandKind.Permission;
			payload = { requestId: response.requestId, approved: response.approved };
		} else if (response?.kind === 'decline') {
			kind = CloudProjectsCommandKind.InputDecline;
			payload = { requestId: response.requestId };
		} else if (this._state.kind === 'waitingForAnswer') {
			const input = this._state.input;
			const answer = request.message.trim();
			if (!answer) {
				return { result: { errorDetails: { message: localize('cloudProjects.chat.typeAnAnswer', "Type your answer, or decline the question."), isExpectedError: true } }, mayHaveBeenSent: false };
			}
			if (!input.allowFreeform && !input.choices.includes(answer)) {
				return { result: { errorDetails: { message: localize('cloudProjects.chat.chooseAnAnswer', "Reply with one of the choices: {0}", input.choices.join(', ')), isExpectedError: true } }, mayHaveBeenSent: false };
			}
			kind = CloudProjectsCommandKind.Input;
			payload = { requestId: input.id, answer };
		} else {
			if (isCloudProjectsMessageTooLong(request.message)) {
				return { result: { errorDetails: { message: localize('cloudProjects.chat.messageTooLong', "A message can be at most {0} KiB of text.", CLOUD_PROJECTS_MAX_MESSAGE_BYTES / 1024), isExpectedError: true } }, mayHaveBeenSent: false };
			}
			const attachments = await this._uploadAttachments(request);
			if (typeof attachments === 'string') {
				return { result: { errorDetails: { message: attachments, isExpectedError: true } }, mayHaveBeenSent: false };
			}
			kind = CloudProjectsCommandKind.Send;
			payload = { text: request.message, attachments: attachments.map(id => ({ id })) };
		}

		const baseline = new Set(this._messages().map(message => message.id));
		const entry = await this._options.outbox.submit(this._options.sessionId, kind, payload);
		if (entry.failure) {
			// Only a definite refusal is taken back; anything else stays in the outbox, which retries or reports it.
			const mayHaveBeenSent = mayCloudProjectsSendHaveBeenDelivered(entry.failure);
			if (!mayHaveBeenSent) {
				this._options.outbox.discard(entry.commandId);
			}
			return { result: { errorDetails: { message: describeFailure(entry.failure, this.isWorker), isExpectedError: true } }, mayHaveBeenSent };
		}
		// The command was accepted: from here on, an error while following must not put the draft back.
		return { result: await this._follow(baseline, progress, token), mayHaveBeenSent: true };
	}

	private _getConfirmationAnswer(request: IChatAgentRequest): { kind: 'permission'; requestId: string; approved: boolean } | { kind: 'decline'; requestId: string } | undefined {
		const accepted = request.acceptedConfirmationData?.find(data => isCloudProjectsPermissionConfirmationData(data) || isCloudProjectsQuestionConfirmationData(data));
		if (isCloudProjectsPermissionConfirmationData(accepted)) {
			return { kind: 'permission', requestId: accepted.permissionId, approved: true };
		}
		if (isCloudProjectsQuestionConfirmationData(accepted)) {
			return { kind: 'decline', requestId: accepted.requestId };
		}
		// Choosing "Reply Instead" on a question leaves the typed text to be sent as the answer.
		const rejected = request.rejectedConfirmationData?.find(isCloudProjectsPermissionConfirmationData);
		return rejected ? { kind: 'permission', requestId: rejected.permissionId, approved: false } : undefined;
	}

	/** Re-encodes and uploads pasted images; returns their identifiers, or the reason they can't be sent. */
	private async _uploadAttachments(request: IChatAgentRequest): Promise<readonly string[] | string> {
		const images = request.variables.variables.filter(isImageVariableEntry).flatMap(entry => entry.value instanceof Uint8Array ? [{ data: entry.value, mimeType: entry.mimeType ?? 'image/png' }] : []);
		if (!images.length) {
			return [];
		}
		if (!this._options.acceptsImages) {
			return localize('cloudProjects.chat.imagesNotSupported', "Images can't be attached in this conversation.");
		}
		const typeProblem = checkCloudProjectsImageTypes(images.map(image => image.mimeType), CLOUD_PROJECTS_MAX_ATTACHMENTS);
		if (typeProblem) {
			return describeImageProblem(typeProblem);
		}
		try {
			const encoded: Uint8Array[] = [];
			for (const image of images) {
				encoded.push(await reencodeCloudProjectsImage(image.data, image.mimeType));
			}
			const sizeProblem = validateCloudProjectsAttachments(encoded.map(data => data.byteLength));
			if (sizeProblem) {
				return describeImageProblem(sizeProblem);
			}
			const ids: string[] = [];
			for (const data of encoded) {
				ids.push(await this._options.backend.uploadAttachment(CLOUD_PROJECTS_UPLOAD_CONTENT_TYPE, data));
			}
			return ids;
		} catch (error) {
			if (error instanceof CloudProjectsImageError) {
				return describeImageProblem(error.problem);
			}
			return localize('cloudProjects.chat.imageUploadFailed', "An image could not be uploaded. {0}", describeFailure(classifyCloudProjectsSendFailure(error), this.isWorker));
		}
	}

	/** Streams what the coordinator does after a send by polling, until its turn ends or the user cancels. */
	private async _follow(baseline: ReadonlySet<string>, progress: (parts: IChatProgress[]) => void, token: CancellationToken): Promise<IChatAgentResult> {
		const shownText = new Map<string, string>();
		const shownTools = new Map<string, string>();
		let lastShown: CloudProjectsChatTurnPart | undefined;
		const startedAt = Date.now();
		let sawActivity = false;
		this._streamingSends++;
		try {
			while (!token.isCancellationRequested && !this._isDisposed) {
				await this._refresh();
				const fresh = this._recent.filter(message => !baseline.has(message.id) && message.role !== 'user' && !message.quiet);
				const parts: IChatProgress[] = [];
				// A message's text can come in several pieces, so what was shown is compared with all its text up to each piece.
				const readText = new Map<string, string>();
				for (const turn of groupCloudProjectMessagesIntoTurns(fresh, false)) {
					for (const part of turn.response) {
						if (part.kind === 'text') {
							const text = (readText.get(part.messageId) ?? '') + part.text;
							readText.set(part.messageId, text);
							const { delta, rewritten } = getCloudProjectsStreamedDelta(shownText.get(part.messageId) ?? '', text);
							if (!rewritten && delta) {
								shownText.set(part.messageId, text);
								parts.push(separateCloudProjectsMessages(lastShown, part, { kind: 'markdownContent', content: createCloudProjectsMarkdown(delta) }));
								lastShown = part;
							}
						} else if (part.kind === 'tool') {
							const toolProgress = getCloudProjectsToolProgress(shownTools, part.tool, { projectName: this._options.getCoordinatorInfo?.()?.projectName, coordinatorSessionId: this._options.sessionId });
							if (toolProgress.length) {
								parts.push(...toolProgress);
								lastShown = part;
							}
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
			const turnId = this._snapshot?.session.activeTurnId;
			if (turnId) {
				await this._options.outbox.submit(this._options.sessionId, CloudProjectsCommandKind.Cancel, { turnId });
			}
		}
		// Whatever was streamed is replaced by the recorded transcript.
		await this._refresh();
		return {};
	}

	/** Chooses the model for later turns. The service refuses while a turn runs. */
	async setModel(modelId: string, settings: { readonly reasoningEffort?: string; readonly autoTier?: string } = {}): Promise<CloudProjectsSendFailure | undefined> {
		if (!canChangeCloudProjectsModel(this._snapshot?.session.status)) {
			return {
				kind: 'rejected', code: 'session_not_ready', message: this.isWorker
					? localize('cloudProjects.chat.modelChangeNotNow.worker', "The model can only be changed while the worker is ready, idle or running.")
					: localize('cloudProjects.chat.modelChangeNotNow', "The model can only be changed while the coordinator is ready, idle or running.")
			};
		}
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
