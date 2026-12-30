/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { timeout } from '../../../../../../base/common/async.js';
import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { createCloudProjectsCommandId } from './cloudProjects.js';
import { CloudProjectsCommandKind } from './cloudProjectsChat.js';
import { ICloudProjectsCommandReceipt, parseCloudProjectsCommandReceipt } from './cloudProjectsChatApi.js';
import {
	CloudProjectInboxAnswers,
	CloudProjectInboxResponse,
	isValidCloudProjectSnoozeUntil,
	normalizeCloudProjectInboxReply,
	validateCloudProjectInboxAnswers,
	normalizeCloudProjectSessionTitle,
	parseCloudProjectsInboxSummary,
	ICloudProjectsInboxSummary,
	ICloudProjectsWorkerList,
	ICloudProjectCommandResult,
	ICloudProjectInboxEntry,
	ICloudProjectMemory,
	ICloudProjectRunning,
	ICloudProjectSessionSummary,
	ICloudProjectSettings,
	ICloudProjectsAccountSettings,
	ICloudProjectsEnvironments,
	ICloudProjectsModel,
	ICloudProjectsPage,
	ICloudProjectStopState,
	ICloudProjectsUserGrant,
	ICloudProjectWorkerLimit,
	isCloudProjectSessionRunning,
	parseCloudProjectCommandResult,
	parseCloudProjectInboxEntry,
	parseCloudProjectInboxEntryEnvelope,
	parseCloudProjectMemory,
	parseCloudProjectRunning,
	parseCloudProjectSessionClose,
	parseCloudProjectSessionSummary,
	parseCloudProjectSettings,
	parseCloudProjectsAccountSettings,
	parseCloudProjectsEnvironments,
	parseCloudProjectsModels,
	parseCloudProjectsPage,
	parseCloudProjectStopState,
	parseCloudProjectsUserGrant,
	parseCloudProjectWorkerLimit,
	ICloudProjectSessionClose,
} from './cloudProjectsDataModels.js';
import { ICloudProjectConnector, ICloudProjectConnectorChange, ICloudProjectSystemAgents, parseCloudProjectConnectorChange, parseCloudProjectConnectors, parseCloudProjectSystemAgents } from './cloudProjectsAgentsConnectorsModels.js';
import { cloudProjectsPaths, ICloudProjectsPageParams } from './cloudProjectsPaths.js';

/**
 * Callers that need to retry a write after an unknown outcome pass the same
 * identifier again (see `nextCloudProjectsCommandId`); otherwise a new one is generated.
 */
export interface ICloudProjectsWriteRequestOptions {
	readonly commandId?: string;
}

export interface ICloudProjectsCancelOptions extends ICloudProjectsWriteRequestOptions {
	/** The turn to cancel; read from the session when not given. */
	readonly turnId?: string;
}

/** Writes guarded by a version read earlier; a 412 response means the data must be re-read. */
export interface ICloudProjectsVersionedWriteOptions extends ICloudProjectsWriteRequestOptions {
	readonly version?: string;
}

/** A change of autonomy; `null` clears the level so the project's own applies, and a field left out is not changed. */
export interface ICloudProjectsAutonomyChange {
	readonly autonomy?: string | null;
	readonly factoryAutonomy?: string | null;
}

/** What an account update sends: both caps and the stored autonomy, which goes back unchanged so the update cannot clear it. */
export interface ICloudProjectsAccountUpdate {
	readonly dailyWorkerCap: number;
	readonly needsYouCap: number;
	readonly autonomy?: string | null;
}

/** The most environments that can be enabled at once. */
export const CLOUD_PROJECTS_MAX_ENABLED_ENVIRONMENTS = 20;

export interface ICloudProjectsAccountWriteOptions extends ICloudProjectsWriteRequestOptions {
	/** The etag as read; an empty string is sent when there is none. */
	readonly expectedETag?: string;
}

export interface ICloudProjectsInboxSettleResult {
	/** The latest known state of the item. */
	readonly item?: ICloudProjectInboxEntry;
	/** True once the service reports the item as resolved or released (or snoozed, for snoozing). */
	readonly settled: boolean;
	/** True if the item was released, meaning the answer will not be delivered. */
	readonly released: boolean;
}

export interface ICloudProjectsInboxRespondOptions extends ICloudProjectsWriteRequestOptions {
	/** Answers keyed by question identifier. */
	readonly answers?: CloudProjectInboxAnswers;
	readonly dontAskAgain?: boolean;
}


export interface ICloudProjectsCancelOptions extends ICloudProjectsWriteRequestOptions {
	/** The turn to cancel; read from the session when omitted. */
	readonly turnId?: string;
}

/** A cancel counts once it was applied or there was nothing to cancel; refused or pending outcomes do not. */
export function isCloudProjectsCancelApplied(result: ICloudProjectCommandResult): boolean {
	return result.status === 'applied' || result.status === 'no_active_turn' || result.status === 'completed' || result.status === 'ok';
}

/** Delays, in milliseconds, between reads of a command receipt while a cancel is only queued. */
export const CLOUD_PROJECTS_CANCEL_POLL_DELAYS = [500, 1000, 2000, 4000] as const;

export interface ICloudProjectsStopOptions extends ICloudProjectsWriteRequestOptions {
	/** Sessions with a running turn; stopping a project does not cancel them. */
	readonly runningSessionIds?: readonly string[];
}

/** The data surface UI features build on. Implemented by the service client and by the mock. */
export interface ICloudProjectsDataProvider {
	// Workers and sessions
	/**
	 * The workers of a project. The active list comes from the project's own route; the archived list is not served
	 * by it, so it falls back to the account's archived sessions filtered by coordinator, once and on request only.
	 */
	listProjectWorkers(scope: ICloudProjectsWorkersScope): Promise<ICloudProjectsWorkerList>;
	sendSessionMessage(sessionId: string, message: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectCommandResult>;
	/** Cancels the running turn; nothing is sent (and `status` is `no_active_turn`) when the session has none. */
	cancelSession(sessionId: string, options?: ICloudProjectsCancelOptions): Promise<ICloudProjectCommandResult>;
	renameSession(sessionId: string, title: string, options?: ICloudProjectsWriteRequestOptions): Promise<void>;
	archiveSession(session: Pick<ICloudProjectSessionSummary, 'sessionId' | 'activeTurnId' | 'status'>, options?: ICloudProjectsWriteRequestOptions): Promise<void>;
	unarchiveSession(sessionId: string, options?: ICloudProjectsWriteRequestOptions): Promise<void>;
	/**
	 * Archives the session, stops its current work and releases the issues and pull requests it holds. Sent with the
	 * identifier only and without a version. Resending the same identifier finishes a close that was incomplete.
	 */
	closeSession(sessionId: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectSessionClose>;

	// Inbox
	/** Per-project counts and versions across every project. */
	getInboxSummary(): Promise<ICloudProjectsInboxSummary>;
	/** Lists one project's inbox; `page` applies only to the open state. */
	listInboxEntries(projectId: string, state: 'open' | 'resolved' | 'snoozed', page?: ICloudProjectsPageParams): Promise<ICloudProjectsPage<ICloudProjectInboxEntry>>;
	getInboxEntry(itemId: string): Promise<ICloudProjectInboxEntry | undefined>;
	respondToInboxEntry(itemId: string, requestId: string, response: CloudProjectInboxResponse, options?: ICloudProjectsInboxRespondOptions): Promise<ICloudProjectsInboxSettleResult>;
	replyToInboxEntry(itemId: string, text: string, options?: ICloudProjectsWriteRequestOptions): Promise<void>;
	/** `until: null` clears the snooze. */
	snoozeInboxEntry(itemId: string, until: string | null, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectsInboxSettleResult>;

	// Settings
	getProjectSettings(projectId: string): Promise<ICloudProjectSettings>;
	getWorkerLimit(projectId: string): Promise<ICloudProjectWorkerLimit>;
	/** A limit of `null` removes the limit. */
	setWorkerLimit(projectId: string, workerLimit: number | null, options?: ICloudProjectsVersionedWriteOptions): Promise<void>;
	getMemory(projectId: string): Promise<ICloudProjectMemory>;
	/** How many sessions of the project are running, from its state. */
	getRunning(projectId: string): Promise<ICloudProjectRunning>;
	setMemory(projectId: string, memory: string, options?: ICloudProjectsVersionedWriteOptions): Promise<void>;
	setProjectAutonomy(projectId: string, change: ICloudProjectsAutonomyChange & { readonly autonomy: string | null }, options?: ICloudProjectsVersionedWriteOptions): Promise<void>;
	setRepositoryAutonomy(projectId: string, repositoryId: string, change: ICloudProjectsAutonomyChange, options?: ICloudProjectsVersionedWriteOptions): Promise<void>;
	getStopState(projectId: string): Promise<ICloudProjectStopState>;
	stopProject(projectId: string, options?: ICloudProjectsStopOptions): Promise<void>;
	resumeProject(projectId: string, options?: ICloudProjectsWriteRequestOptions): Promise<void>;
	getAccountSettings(): Promise<ICloudProjectsAccountSettings>;
	/** Sends the settings with the etag that was read as `expectedETag`; a stale etag is a conflict (409). */
	setAccountSettings(settings: ICloudProjectsAccountUpdate, options?: ICloudProjectsAccountWriteOptions): Promise<void>;

	// Account
	getUserGrant(): Promise<ICloudProjectsUserGrant>;
	listEnvironments(): Promise<ICloudProjectsEnvironments>;
	/** Enables exactly these environments. A changed generation is a conflict (409). There is no command identifier. */
	setEnabledEnvironments(ids: readonly string[], expectedGeneration: number): Promise<void>;
	listCopilotModels(): Promise<readonly ICloudProjectsModel[]>;

	// Built-in agents and connectors
	listSystemAgents(projectId: string): Promise<ICloudProjectSystemAgents>;
	/** Changes the instructions or whether the agent is on. A stale revision is refused with a conflict. */
	saveSystemAgent(projectId: string, role: string, change: { readonly prompt: string } | { readonly enabled: boolean }, options: { readonly revisionId: string }): Promise<void>;
	restoreSystemAgent(projectId: string, role: string, options?: ICloudProjectsWriteRequestOptions): Promise<void>;
	listConnectors(): Promise<readonly ICloudProjectConnector[]>;
	/** The answer can carry the address where the person must give consent. */
	connectConnector(name: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectConnectorChange>;
	disconnectConnector(name: string, options?: ICloudProjectsWriteRequestOptions): Promise<void>;
}

/** Delays, in milliseconds, between re-reads of an inbox item after an answer was accepted but not yet applied. */
export const CLOUD_PROJECTS_INBOX_POLL_DELAYS = [2000, 4000, 8000, 16000] as const;

/** An item that is open again with `released` was not delivered; `released` beside `answering` is a leftover of an earlier attempt. */
function isReleased(entry: ICloudProjectInboxEntry): boolean {
	return !!entry.released && entry.answering === undefined && entry.state !== 'resolved';
}

const maxStopAttempts = 3;
const defaultActivityMaxPages = 20;

/** Which workers to list: those of one project, and for the archived list also those of its coordinator. */
export interface ICloudProjectsWorkersScope {
	readonly projectId: string;
	readonly coordinatorSessionId?: string;
	readonly view?: 'active' | 'archived';
}

export interface ICloudProjectsDataClientOptions {
	/** Injectable so tests do not wait in real time. */
	readonly delay?: (milliseconds: number) => Promise<void>;
	readonly createCommandId?: () => string;
}

/** Cloud Projects data access over the service API. Performs no UI. */
export class CloudProjectsDataClient implements ICloudProjectsDataProvider {
	private readonly _delay: (milliseconds: number) => Promise<void>;
	private readonly _createCommandId: () => string;
	private readonly _inFlight = new Map<string, Promise<unknown>>();

	constructor(private readonly _api: CloudProjectsApiClient, options: ICloudProjectsDataClientOptions = {}) {
		this._delay = options.delay ?? (milliseconds => timeout(milliseconds));
		this._createCommandId = options.createCommandId ?? createCloudProjectsCommandId;
	}

	//#region Workers and sessions

	listProjectWorkers(scope: ICloudProjectsWorkersScope): Promise<ICloudProjectsWorkerList> {
		const view = scope.view ?? 'active';
		const key = `workers:${scope.projectId}:${view}:${scope.coordinatorSessionId ?? ''}`;
		return this._shared(key, () => view === 'archived' ? this._listArchivedWorkers(scope) : this._listActiveWorkers(scope.projectId));
	}

	private async _listActiveWorkers(projectId: string): Promise<ICloudProjectsWorkerList> {
		return this._readSessionPages(cursor => cloudProjectsPaths.workers(projectId, { cursor }), ['workers', 'sessions', 'items'], session => session.archived !== true);
	}

	private async _listArchivedWorkers(scope: ICloudProjectsWorkersScope): Promise<ICloudProjectsWorkerList> {
		const coordinatorSessionId = scope.coordinatorSessionId;
		return this._readSessionPages(cursor => cloudProjectsPaths.sessions('archived', { cursor }), ['sessions', 'items'], session => coordinatorSessionId !== undefined && session.parentSessionId === coordinatorSessionId);
	}

	/** Follows the cursor to the end. A later page that fails, or too many pages, leave the list incomplete instead of failing it. */
	private async _readSessionPages(path: (cursor: string | undefined) => string, keys: readonly string[], include: (session: ICloudProjectSessionSummary) => boolean): Promise<ICloudProjectsWorkerList> {
		const workers: ICloudProjectSessionSummary[] = [];
		const seen = new Set<string>();
		let cursor: string | undefined;
		for (let pages = 0; pages < defaultActivityMaxPages; pages++) {
			let page: ICloudProjectsPage<ICloudProjectSessionSummary>;
			try {
				page = parseCloudProjectsPage(await this._api.get<unknown>(path(cursor)), keys, parseCloudProjectSessionSummary);
			} catch (error) {
				if (pages === 0) {
					throw error;
				}
				return { workers, complete: false };
			}
			workers.push(...page.items.filter(include));
			if (!page.nextCursor) {
				return { workers, complete: true };
			}
			if (seen.has(page.nextCursor)) {
				return { workers, complete: false };
			}
			seen.add(page.nextCursor);
			cursor = page.nextCursor;
		}
		return { workers, complete: false };
	}

	/** Callers that ask for the same read at the same time share one request. */
	private _shared<T>(key: string, read: () => Promise<T>): Promise<T> {
		const running = this._inFlight.get(key) as Promise<T> | undefined;
		if (running) {
			return running;
		}
		const promise = read().finally(() => this._inFlight.delete(key));
		this._inFlight.set(key, promise);
		return promise;
	}

	sendSessionMessage(sessionId: string, message: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectCommandResult> {
		return this._command(sessionId, CloudProjectsCommandKind.Send, { text: message }, options);
	}

	async cancelSession(sessionId: string, options?: ICloudProjectsCancelOptions): Promise<ICloudProjectCommandResult> {
		const turnId = options?.turnId ?? await this._readActiveTurnId(sessionId);
		if (!turnId) {
			return { commandId: options?.commandId ?? '', status: 'no_active_turn', sessionId };
		}
		try {
			return await this._command(sessionId, CloudProjectsCommandKind.Cancel, { turnId }, options);
		} catch (error) {
			// The turn ended in the meantime, which is what cancelling was after.
			if (error instanceof CloudProjectsApiError && error.code === 'no_active_turn') {
				return { commandId: options?.commandId ?? '', status: 'no_active_turn', sessionId };
			}
			throw error;
		}
	}

	private async _readActiveTurnId(sessionId: string): Promise<string | undefined> {
		const record = await this._api.get<{ session?: { activeTurnId?: unknown } } | undefined>(cloudProjectsPaths.session(sessionId));
		const turnId = record?.session?.activeTurnId;
		return typeof turnId === 'string' && turnId ? turnId : undefined;
	}

	async renameSession(sessionId: string, title: string, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		const normalized = normalizeCloudProjectSessionTitle(title);
		if (normalized === undefined) {
			throw new TypeError('A session title has 1-200 characters.');
		}
		await this._api.write(cloudProjectsPaths.sessionRename(sessionId), { commandId: this._commandId(options), title: normalized });
	}

	/** Archiving does not stop a running turn, so a running session is cancelled first. */
	async archiveSession(session: Pick<ICloudProjectSessionSummary, 'sessionId' | 'activeTurnId' | 'status'>, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		if (isCloudProjectSessionRunning(session)) {
			const cancelled = await this.cancelSession(session.sessionId, { turnId: session.activeTurnId });
			if (!isCloudProjectsCancelApplied(cancelled) && !(cancelled.status === 'accepted' && await this._waitForCancel(cancelled.commandId))) {
				const queued = cancelled.status === 'accepted';
				throw new CloudProjectsApiError(queued ? 'The cancel is still queued, so the session was not archived.' : 'The running turn was not cancelled, so the session was not archived.', queued ? 'cancel_unconfirmed' : 'cancel_not_applied', undefined, false);
			}
		}
		await this._api.write(cloudProjectsPaths.sessionArchive(session.sessionId), { commandId: this._commandId(options), archived: true });
	}

	/** An accepted cancel is only queued: reads its receipt, within a bound, until it is applied. Anything else is not confirmation. */
	private async _waitForCancel(commandId: string): Promise<boolean> {
		for (const delay of CLOUD_PROJECTS_CANCEL_POLL_DELAYS) {
			await this._delay(delay);
			let receipt: ICloudProjectsCommandReceipt;
			try {
				receipt = parseCloudProjectsCommandReceipt(commandId, await this._api.get<unknown>(`commands/${encodeURIComponent(commandId)}`));
			} catch {
				continue;
			}
			if (receipt.status === 'delivered') {
				return true;
			}
			if (receipt.status === 'rejected' || receipt.status === 'notFound') {
				return false;
			}
		}
		return false;
	}

	async unarchiveSession(sessionId: string, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		await this._api.write(cloudProjectsPaths.sessionArchive(sessionId), { commandId: this._commandId(options), archived: false });
	}

	async closeSession(sessionId: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectSessionClose> {
		return parseCloudProjectSessionClose(await this._api.write<unknown>(cloudProjectsPaths.sessionClose(sessionId), { commandId: this._commandId(options) }));
	}

	private async _command(sessionId: string, kind: CloudProjectsCommandKind, payload: Readonly<Record<string, unknown>>, options: ICloudProjectsWriteRequestOptions | undefined): Promise<ICloudProjectCommandResult> {
		const commandId = this._commandId(options);
		const response = await this._api.write<unknown>(cloudProjectsPaths.sessionCommands(sessionId), { commandId, kind, payload });
		return parseCloudProjectCommandResult(response, commandId);
	}

	//#endregion

	//#region Inbox

	/** What the last inbox summary said about the service: whether a snooze takes a command identifier and whether "don't ask again" is offered. */
	private _inboxFlags = { snoozeCommands: false, seen: false };

	async getInboxSummary(): Promise<ICloudProjectsInboxSummary> {
		return this._shared('inbox', async () => {
			const summary = parseCloudProjectsInboxSummary(await this._api.get<unknown>(cloudProjectsPaths.inbox()));
			this._inboxFlags = { snoozeCommands: summary.snoozeCommands === true, seen: summary.seen === true };
			return summary;
		});
	}

	async listInboxEntries(projectId: string, state: 'open' | 'resolved' | 'snoozed', page: ICloudProjectsPageParams = {}): Promise<ICloudProjectsPage<ICloudProjectInboxEntry>> {
		const result = parseCloudProjectsPage(await this._api.get<unknown>(cloudProjectsPaths.projectInbox(projectId, state, clampPage(page, 100))), ['items', 'inbox'], parseCloudProjectInboxEntry);
		return state === 'open' ? result : { items: result.items };
	}

	async getInboxEntry(itemId: string): Promise<ICloudProjectInboxEntry | undefined> {
		return parseCloudProjectInboxEntryEnvelope(await this._api.get<unknown>(cloudProjectsPaths.inboxItem(itemId)));
	}

	respondToInboxEntry(itemId: string, requestId: string, response: CloudProjectInboxResponse, options: ICloudProjectsInboxRespondOptions = {}): Promise<ICloudProjectsInboxSettleResult> {
		const answers = options.answers && Object.keys(options.answers).length > 0 ? options.answers : undefined;
		const answersProblem = answers ? validateCloudProjectInboxAnswers(answers) : undefined;
		if (answersProblem) {
			return Promise.reject(new TypeError(answersProblem));
		}
		// "Don't ask again" only goes with decline or cancel, and only where the service offers it.
		const dontAskAgain = options.dontAskAgain !== undefined && response !== 'accept' && this._inboxFlags.seen ? options.dontAskAgain : undefined;
		const body = {
			requestId,
			response,
			...(answers ? { answers } : {}),
			...(dontAskAgain !== undefined ? { dontAskAgain } : {}),
		};
		return this._submitInbox(itemId, cloudProjectsPaths.inboxResponse(itemId), body, entry => entry.state === 'resolved' || isReleased(entry), options);
	}

	async replyToInboxEntry(itemId: string, text: string, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		const normalized = normalizeCloudProjectInboxReply(text);
		if (normalized === undefined) {
			throw new TypeError('A reply has 1-2,000 characters.');
		}
		await this._api.write(cloudProjectsPaths.inboxReply(itemId), { commandId: this._commandId(options), text: normalized });
	}

	/** A snooze carries a command identifier only while the inbox summary says the service takes one; setting the same time again is harmless. */
	snoozeInboxEntry(itemId: string, until: string | null, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectsInboxSettleResult> {
		if (!isValidCloudProjectSnoozeUntil(until)) {
			return Promise.reject(new TypeError('A snooze ends within 30 days.'));
		}
		// An item stays open while snoozed, so the snooze is what shows whether the change took effect.
		const isSettled = () => true;
		return this._submitInbox(itemId, cloudProjectsPaths.inboxSnooze(itemId), { until }, isSettled, options, this._inboxFlags.snoozeCommands ? 'commandId' : 'none');
	}

	/**
	 * An answer can be accepted (HTTP 202) before it is applied. Until the item reports
	 * a settled state, it is re-read after 2, 4, 8 and 16 seconds, until it is resolved or released. A 503
	 * `inbox_delivery_failed` is a definite refusal and propagates without a retry.
	 */
	private async _submitInbox(itemId: string, path: string, body: Readonly<Record<string, unknown>>, isSettled: (entry: ICloudProjectInboxEntry) => boolean, options: ICloudProjectsWriteRequestOptions | undefined, idField: 'commandId' | 'none' = 'commandId'): Promise<ICloudProjectsInboxSettleResult> {
		const response = idField === 'none'
			? await this._api.write<unknown>(path, body, { idField })
			: await this._api.write<unknown>(path, { commandId: this._commandId(options), ...body });
		let item = parseCloudProjectInboxEntryEnvelope(response);
		const resolvedByStatus = asRecordStatus(response) === 'resolved';
		const evaluate = (entry: ICloudProjectInboxEntry | undefined): ICloudProjectsInboxSettleResult | undefined =>
			entry && isSettled(entry) ? { item: entry, settled: true, released: isReleased(entry) } : resolvedByStatus && !entry ? { settled: true, released: false } : undefined;

		let result = evaluate(item);
		for (const delay of CLOUD_PROJECTS_INBOX_POLL_DELAYS) {
			if (result) {
				return result;
			}
			await this._delay(delay);
			item = await this.getInboxEntry(itemId) ?? item;
			result = evaluate(item);
		}
		return result ?? { item, settled: false, released: false };
	}

	//#endregion

	//#region Settings

	async getProjectSettings(projectId: string): Promise<ICloudProjectSettings> {
		return parseCloudProjectSettings(await this._api.get<unknown>(cloudProjectsPaths.projectSettings(projectId)));
	}

	async getWorkerLimit(projectId: string): Promise<ICloudProjectWorkerLimit> {
		return parseCloudProjectWorkerLimit(await this._api.get<unknown>(cloudProjectsPaths.workerLimit(projectId)));
	}

	async setWorkerLimit(projectId: string, workerLimit: number | null, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		await this._put(cloudProjectsPaths.workerLimit(projectId), { limit: workerLimit }, options);
	}

	async getRunning(projectId: string): Promise<ICloudProjectRunning> {
		return parseCloudProjectRunning(await this._api.get<unknown>(cloudProjectsPaths.projectState(projectId)));
	}

	async getMemory(projectId: string): Promise<ICloudProjectMemory> {
		return parseCloudProjectMemory(await this._api.get<unknown>(cloudProjectsPaths.memory(projectId)));
	}

	async setMemory(projectId: string, memory: string, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		await this._put(cloudProjectsPaths.memory(projectId), { text: memory }, options);
	}

	async setProjectAutonomy(projectId: string, change: ICloudProjectsAutonomyChange & { readonly autonomy: string | null }, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		await this._put(cloudProjectsPaths.projectSettings(projectId), { ...change }, options);
	}

	async setRepositoryAutonomy(projectId: string, repositoryId: string, change: ICloudProjectsAutonomyChange, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		await this._put(cloudProjectsPaths.repositoryAutonomy(projectId, repositoryId), { ...change }, options);
	}

	async getStopState(projectId: string): Promise<ICloudProjectStopState> {
		return parseCloudProjectStopState(await this._api.get<unknown>(cloudProjectsPaths.stop(projectId)));
	}

	/**
	 * Stopping holds commands and pauses automations but does not cancel a running turn, so running
	 * sessions are cancelled first (a cancel could otherwise be held). A 503 `project_stop_incomplete`
	 * is resent with the identical request.
	 */
	async stopProject(projectId: string, options: ICloudProjectsStopOptions = {}): Promise<void> {
		for (const sessionId of options.runningSessionIds ?? []) {
			await this.cancelSession(sessionId);
		}
		await this._setStopped(projectId, true, options);
	}

	resumeProject(projectId: string, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		return this._setStopped(projectId, false, options);
	}

	/**
	 * The one implementation of stop and resume (`PUT` without `If-Match`). A 503 `project_stop_incomplete` or
	 * `project_resume_incomplete` is resent with the identical request; a 409 `project_stop_conflict` is surfaced
	 * so the caller re-reads the state.
	 */
	private async _setStopped(projectId: string, stopped: boolean, options: ICloudProjectsWriteRequestOptions | undefined): Promise<void> {
		const body = { commandId: this._commandId(options), stopped };
		const incompleteCode = stopped ? 'project_stop_incomplete' : 'project_resume_incomplete';
		for (let attempt = 1; ; attempt++) {
			try {
				await this._api.write(cloudProjectsPaths.stop(projectId), body, { method: 'PUT' });
				return;
			} catch (error) {
				if (!(error instanceof CloudProjectsApiError) || error.code !== incompleteCode || attempt >= maxStopAttempts) {
					throw error;
				}
			}
		}
	}

	async getAccountSettings(): Promise<ICloudProjectsAccountSettings> {
		return parseCloudProjectsAccountSettings(await this._api.get<unknown>(cloudProjectsPaths.accountSettings()));
	}

	async setAccountSettings(settings: ICloudProjectsAccountUpdate, options?: ICloudProjectsAccountWriteOptions): Promise<void> {
		await this._api.write(cloudProjectsPaths.accountSettings(), {
			commandId: this._commandId(options),
			expectedETag: options?.expectedETag ?? '',
			autonomy: settings.autonomy,
			dailyWorkerCap: settings.dailyWorkerCap,
			needsYouCap: settings.needsYouCap,
		}, { method: 'PUT' });
	}

	//#region Built-in agents and connectors

	async listSystemAgents(projectId: string): Promise<ICloudProjectSystemAgents> {
		return parseCloudProjectSystemAgents(await this._api.get<unknown>(cloudProjectsPaths.systemAgents(projectId)));
	}

	// This write carries a revision but no command id, so a resend after a lost answer would conflict with its own write. It is sent once and the caller re-reads and compares.
	async saveSystemAgent(projectId: string, role: string, change: { readonly prompt: string } | { readonly enabled: boolean }, options: { readonly revisionId: string }): Promise<void> {
		await this._api.write(cloudProjectsPaths.systemAgent(projectId, role), { ...change, revisionId: options.revisionId }, { method: 'PUT', idField: 'none', retries: 0 });
	}

	async restoreSystemAgent(projectId: string, role: string, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		await this._api.write(cloudProjectsPaths.systemAgentRestore(projectId, role), { commandId: this._commandId(options) }, {});
	}

	async listConnectors(): Promise<readonly ICloudProjectConnector[]> {
		return parseCloudProjectConnectors(await this._api.get<unknown>(cloudProjectsPaths.connectors()));
	}

	async connectConnector(name: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectConnectorChange> {
		return parseCloudProjectConnectorChange(await this._api.write<unknown>(cloudProjectsPaths.connectorConnection(name), { commandId: this._commandId(options) }, { method: 'PUT' }));
	}

	async disconnectConnector(name: string, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		await this._api.write(cloudProjectsPaths.connectorConnection(name), { commandId: this._commandId(options) }, { method: 'DELETE' });
	}

	//#endregion

	private async _put(path: string, body: Readonly<Record<string, unknown>>, options: ICloudProjectsVersionedWriteOptions | undefined): Promise<void> {
		await this._api.write(path, { commandId: this._commandId(options), ...body }, { method: 'PUT', headers: versionHeaders(options) });
	}

	//#endregion

	//#region Account

	async getUserGrant(): Promise<ICloudProjectsUserGrant> {
		return parseCloudProjectsUserGrant(await this._api.get<unknown>(cloudProjectsPaths.userGrant()));
	}

	async listEnvironments(): Promise<ICloudProjectsEnvironments> {
		return parseCloudProjectsEnvironments(await this._api.get<unknown>(cloudProjectsPaths.environments()));
	}

	async setEnabledEnvironments(ids: readonly string[], expectedGeneration: number): Promise<void> {
		await this._api.write(cloudProjectsPaths.enabledEnvironments(), { expectedGeneration, ids: ids.slice(0, CLOUD_PROJECTS_MAX_ENABLED_ENVIRONMENTS) }, { method: 'PUT', idField: 'none', retries: 0 });
	}

	async listCopilotModels(): Promise<readonly ICloudProjectsModel[]> {
		return parseCloudProjectsModels(await this._api.get<unknown>(cloudProjectsPaths.copilotModels()));
	}

	//#endregion

	private _commandId(options: ICloudProjectsWriteRequestOptions | undefined): string {
		return options?.commandId ?? this._createCommandId();
	}
}

export function versionHeaders(options: ICloudProjectsVersionedWriteOptions | undefined): Record<string, string> | undefined {
	const version = options?.version;
	if (!version) {
		return undefined;
	}
	// The body's etag is the bare value; a header carries it quoted. One that is already quoted is sent as it is.
	return { 'If-Match': /^(W\/)?".*"$/.test(version) ? version : `"${version}"` };
}

/** The service accepts 1-`max` rows per page. */
function clampPage(page: ICloudProjectsPageParams, max: number): ICloudProjectsPageParams {
	return page.limit === undefined ? page : { ...page, limit: Math.min(max, Math.max(1, Math.floor(page.limit))) };
}

function asRecordStatus(value: unknown): string | undefined {
	const status = typeof value === 'object' && value !== null ? (value as { status?: unknown }).status : undefined;
	return typeof status === 'string' ? status : undefined;
}
