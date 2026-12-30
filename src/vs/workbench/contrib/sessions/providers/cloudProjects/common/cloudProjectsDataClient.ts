/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { timeout } from '../../../../../../base/common/async.js';
import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { createCloudProjectsCommandId, createCloudProjectsRequestId } from './cloudProjects.js';
import {
	CloudProjectInboxState,
	filterCoordinatorWorkers,
	ICloudProjectActivityRow,
	ICloudProjectAutomationDetails,
	ICloudProjectAutomationInput,
	ICloudProjectAutomationProposal,
	ICloudProjectAutomationRun,
	ICloudProjectAutomationRunResult,
	ICloudProjectCommandResult,
	ICloudProjectInboxEntry,
	ICloudProjectLibraryItem,
	ICloudProjectMemory,
	ICloudProjectSessionSummary,
	ICloudProjectSettings,
	ICloudProjectsAccountSettings,
	ICloudProjectsEnvironment,
	ICloudProjectsModel,
	ICloudProjectsPage,
	ICloudProjectStopState,
	ICloudProjectsUserGrant,
	ICloudProjectWorkerLimit,
	isCloudProjectSessionRunning,
	parseCloudProjectActivityPage,
	parseCloudProjectAutomationDetails,
	parseCloudProjectAutomationProposal,
	parseCloudProjectAutomationRun,
	parseCloudProjectAutomationRunResult,
	serializeCloudProjectAutomationTriggers,
	parseCloudProjectCommandResult,
	parseCloudProjectInboxEntry,
	parseCloudProjectInboxEntryEnvelope,
	parseCloudProjectLibraryPage,
	parseCloudProjectMemory,
	parseCloudProjectSessionSummary,
	parseCloudProjectSettings,
	parseCloudProjectsAccountSettings,
	parseCloudProjectsEnvironments,
	parseCloudProjectsModels,
	parseCloudProjectsPage,
	parseCloudProjectStopState,
	parseCloudProjectsUserGrant,
	parseCloudProjectWorkerLimit,
} from './cloudProjectsDataModels.js';
import { cloudProjectsPaths, ICloudProjectsPageParams } from './cloudProjectsPaths.js';

/**
 * Callers that need to retry a write after an unknown outcome pass the same
 * identifier again (see `nextCloudProjectsCommandId`); otherwise a new one is generated.
 */
export interface ICloudProjectsWriteRequestOptions {
	readonly commandId?: string;
}

/** Writes guarded by a version read earlier; a 412 response means the data must be re-read. */
export interface ICloudProjectsVersionedWriteOptions extends ICloudProjectsWriteRequestOptions {
	readonly version?: string;
}

export interface ICloudProjectsInboxSettleResult {
	/** The latest known state of the item. */
	readonly item?: ICloudProjectInboxEntry;
	/** True once the service reports the item as resolved or released (or snoozed, for snoozing). */
	readonly settled: boolean;
	/** True if the item was released, meaning the answer will not be delivered. */
	readonly released: boolean;
}

export interface ICloudProjectsListActivityOptions {
	readonly limit?: number;
	/** Upper bound on pages fetched; a page may hold more rows than `limit`. */
	readonly maxPages?: number;
	readonly maxItems?: number;
}

export interface ICloudProjectsStopOptions extends ICloudProjectsWriteRequestOptions {
	/** Sessions with a running turn; stopping a project does not cancel them. */
	readonly runningSessionIds?: readonly string[];
}

/** The data surface UI features build on. Implemented by the service client and by the mock. */
export interface ICloudProjectsDataProvider {
	// Workers and sessions
	listWorkerSessions(projectId: string): Promise<readonly ICloudProjectSessionSummary[]>;
	listCoordinatorWorkers(coordinatorSessionId: string, view?: 'active' | 'archived'): Promise<readonly ICloudProjectSessionSummary[]>;
	listSessionSummaries(view: 'active' | 'archived'): Promise<readonly ICloudProjectSessionSummary[]>;
	sendSessionMessage(sessionId: string, message: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectCommandResult>;
	startWorker(coordinatorSessionId: string, prompt: string, repositoryId?: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectCommandResult>;
	cancelSession(sessionId: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectCommandResult>;
	renameSession(sessionId: string, title: string, options?: ICloudProjectsWriteRequestOptions): Promise<void>;
	archiveSession(session: Pick<ICloudProjectSessionSummary, 'sessionId' | 'activeTurnId' | 'status'>, options?: ICloudProjectsWriteRequestOptions): Promise<void>;
	closeSession(sessionId: string, options?: ICloudProjectsWriteRequestOptions): Promise<void>;

	// Inbox
	listInboxEntries(projectId?: string, state?: 'open' | 'resolved' | 'snoozed', page?: ICloudProjectsPageParams): Promise<ICloudProjectsPage<ICloudProjectInboxEntry>>;
	getInboxEntry(itemId: string): Promise<ICloudProjectInboxEntry | undefined>;
	respondToInboxEntry(itemId: string, response: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectsInboxSettleResult>;
	replyToInboxEntry(itemId: string, text: string, options?: ICloudProjectsWriteRequestOptions): Promise<void>;
	snoozeInboxEntry(itemId: string, until: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectsInboxSettleResult>;

	// Overview and library
	listActivityPage(projectId: string, page?: ICloudProjectsPageParams): Promise<ICloudProjectsPage<ICloudProjectActivityRow>>;
	listActivityRows(projectId: string, options?: ICloudProjectsListActivityOptions): Promise<readonly ICloudProjectActivityRow[]>;
	listLibraryPage(projectId: string, page?: ICloudProjectsPageParams): Promise<ICloudProjectsPage<ICloudProjectLibraryItem>>;

	// Automations
	listAutomationDetails(projectId: string): Promise<readonly ICloudProjectAutomationDetails[]>;
	createAutomation(projectId: string, input: ICloudProjectAutomationInput, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectAutomationDetails | undefined>;
	updateAutomation(projectId: string, automationId: string, input: ICloudProjectAutomationInput, options?: ICloudProjectsVersionedWriteOptions): Promise<ICloudProjectAutomationDetails | undefined>;
	deleteAutomation(projectId: string, automationId: string, options?: ICloudProjectsVersionedWriteOptions): Promise<void>;
	runAutomation(projectId: string, automationId: string, options?: { readonly requestId?: string }): Promise<ICloudProjectAutomationRunResult>;
	listAutomationRuns(projectId: string, automationId: string): Promise<readonly ICloudProjectAutomationRun[]>;
	setAutomationEnabled(projectId: string, automationId: string, enabled: boolean, options?: ICloudProjectsWriteRequestOptions): Promise<void>;
	listAutomationProposals(projectId: string): Promise<readonly ICloudProjectAutomationProposal[]>;
	resolveAutomationProposal(projectId: string, proposalId: string, accept: boolean, options?: ICloudProjectsWriteRequestOptions): Promise<void>;

	// Settings
	getProjectSettings(projectId: string): Promise<ICloudProjectSettings>;
	getWorkerLimit(projectId: string): Promise<ICloudProjectWorkerLimit>;
	setWorkerLimit(projectId: string, workerLimit: number, options?: ICloudProjectsVersionedWriteOptions): Promise<void>;
	getMemory(projectId: string): Promise<ICloudProjectMemory>;
	setMemory(projectId: string, memory: string, options?: ICloudProjectsVersionedWriteOptions): Promise<void>;
	setRepositoryAutonomy(projectId: string, repositoryId: string, autonomy: string, options?: ICloudProjectsVersionedWriteOptions): Promise<void>;
	getStopState(projectId: string): Promise<ICloudProjectStopState>;
	stopProject(projectId: string, options?: ICloudProjectsStopOptions): Promise<void>;
	resumeProject(projectId: string, options?: ICloudProjectsWriteRequestOptions): Promise<void>;
	getAccountSettings(): Promise<ICloudProjectsAccountSettings>;
	setAccountSettings(settings: Omit<ICloudProjectsAccountSettings, 'version'>, options?: ICloudProjectsVersionedWriteOptions): Promise<void>;

	// Account
	getUserGrant(): Promise<ICloudProjectsUserGrant>;
	listEnvironments(): Promise<readonly ICloudProjectsEnvironment[]>;
	listCopilotModels(): Promise<readonly ICloudProjectsModel[]>;
}

/** Delays, in milliseconds, between re-reads of an inbox item after an answer was accepted but not yet applied. */
export const CLOUD_PROJECTS_INBOX_POLL_DELAYS = [2000, 4000, 8000, 16000] as const;

const maxStopAttempts = 3;
const defaultActivityMaxPages = 20;

export interface ICloudProjectsDataClientOptions {
	/** Injectable so tests do not wait in real time. */
	readonly delay?: (milliseconds: number) => Promise<void>;
	readonly createCommandId?: () => string;
	readonly createRequestId?: () => string;
}

/** Cloud Projects data access over the service API. Performs no UI. */
export class CloudProjectsDataClient implements ICloudProjectsDataProvider {
	private readonly _delay: (milliseconds: number) => Promise<void>;
	private readonly _createCommandId: () => string;
	private readonly _createRequestId: () => string;

	constructor(private readonly _api: CloudProjectsApiClient, options: ICloudProjectsDataClientOptions = {}) {
		this._delay = options.delay ?? (milliseconds => timeout(milliseconds));
		this._createCommandId = options.createCommandId ?? createCloudProjectsCommandId;
		this._createRequestId = options.createRequestId ?? createCloudProjectsRequestId;
	}

	//#region Workers and sessions

	async listWorkerSessions(projectId: string): Promise<readonly ICloudProjectSessionSummary[]> {
		return parseCloudProjectsPage(await this._api.get<unknown>(cloudProjectsPaths.workers(projectId)), ['workers', 'sessions', 'items'], parseCloudProjectSessionSummary).items;
	}

	async listCoordinatorWorkers(coordinatorSessionId: string, view: 'active' | 'archived' = 'active'): Promise<readonly ICloudProjectSessionSummary[]> {
		return filterCoordinatorWorkers(await this.listSessionSummaries(view), coordinatorSessionId);
	}

	async listSessionSummaries(view: 'active' | 'archived'): Promise<readonly ICloudProjectSessionSummary[]> {
		const sessions: ICloudProjectSessionSummary[] = [];
		const seen = new Set<string>();
		let cursor: string | undefined;
		for (let pages = 0; pages < defaultActivityMaxPages; pages++) {
			const page = parseCloudProjectsPage(await this._api.get<unknown>(cloudProjectsPaths.sessions(view, { cursor })), ['sessions', 'items'], parseCloudProjectSessionSummary);
			sessions.push(...page.items);
			if (!page.nextCursor || seen.has(page.nextCursor)) {
				break;
			}
			seen.add(page.nextCursor);
			cursor = page.nextCursor;
		}
		return sessions;
	}

	sendSessionMessage(sessionId: string, message: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectCommandResult> {
		return this._command(sessionId, { type: 'message', text: message }, options);
	}

	startWorker(coordinatorSessionId: string, prompt: string, repositoryId?: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectCommandResult> {
		return this._command(coordinatorSessionId, { type: 'start_worker', text: prompt, repositoryId }, options);
	}

	cancelSession(sessionId: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectCommandResult> {
		return this._command(sessionId, { type: 'cancel' }, options);
	}

	async renameSession(sessionId: string, title: string, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		await this._api.write(cloudProjectsPaths.sessionRename(sessionId), { commandId: this._commandId(options), title });
	}

	/** Archiving does not stop a running turn, so a running session is cancelled first. */
	async archiveSession(session: Pick<ICloudProjectSessionSummary, 'sessionId' | 'activeTurnId' | 'status'>, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		if (isCloudProjectSessionRunning(session)) {
			await this.cancelSession(session.sessionId);
		}
		await this._api.write(cloudProjectsPaths.sessionArchive(session.sessionId), { commandId: this._commandId(options) });
	}

	async closeSession(sessionId: string, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		await this._api.write(cloudProjectsPaths.sessionClose(sessionId), { commandId: this._commandId(options) });
	}

	private async _command(sessionId: string, body: Readonly<Record<string, unknown>>, options: ICloudProjectsWriteRequestOptions | undefined): Promise<ICloudProjectCommandResult> {
		const commandId = this._commandId(options);
		const response = await this._api.write<unknown>(cloudProjectsPaths.sessionCommands(sessionId), { commandId, ...body });
		return parseCloudProjectCommandResult(response, commandId);
	}

	//#endregion

	//#region Inbox

	async listInboxEntries(projectId?: string, state?: 'open' | 'resolved' | 'snoozed', page: ICloudProjectsPageParams = {}): Promise<ICloudProjectsPage<ICloudProjectInboxEntry>> {
		const path = projectId ? cloudProjectsPaths.projectInbox(projectId, state, page) : cloudProjectsPaths.inbox(page);
		const result = parseCloudProjectsPage(await this._api.get<unknown>(path), ['items', 'inbox'], parseCloudProjectInboxEntry);
		return !projectId && state ? { ...result, items: result.items.filter(item => item.state === state) } : result;
	}

	async getInboxEntry(itemId: string): Promise<ICloudProjectInboxEntry | undefined> {
		return parseCloudProjectInboxEntryEnvelope(await this._api.get<unknown>(cloudProjectsPaths.inboxItem(itemId)));
	}

	respondToInboxEntry(itemId: string, response: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectsInboxSettleResult> {
		return this._submitInbox(itemId, cloudProjectsPaths.inboxResponse(itemId), { response }, ['resolved', 'released'], options);
	}

	async replyToInboxEntry(itemId: string, text: string, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		await this._api.write(cloudProjectsPaths.inboxReply(itemId), { commandId: this._commandId(options), text });
	}

	snoozeInboxEntry(itemId: string, until: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectsInboxSettleResult> {
		return this._submitInbox(itemId, cloudProjectsPaths.inboxSnooze(itemId), { until }, ['snoozed', 'resolved', 'released'], options);
	}

	/**
	 * An answer can be accepted (HTTP 202) before it is applied. Until the item reports
	 * a settled state, it is re-read after 2, 4, 8 and 16 seconds. A 503
	 * `inbox_delivery_failed` is a definite refusal and propagates without a retry.
	 */
	private async _submitInbox(itemId: string, path: string, body: Readonly<Record<string, unknown>>, settledStates: readonly CloudProjectInboxState[], options: ICloudProjectsWriteRequestOptions | undefined): Promise<ICloudProjectsInboxSettleResult> {
		const response = await this._api.write<unknown>(path, { commandId: this._commandId(options), ...body });
		let item = parseCloudProjectInboxEntryEnvelope(response);
		const evaluate = (entry: ICloudProjectInboxEntry | undefined): ICloudProjectsInboxSettleResult | undefined =>
			entry && settledStates.includes(entry.state) ? { item: entry, settled: true, released: entry.state === 'released' } : undefined;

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

	//#region Overview and library

	async listActivityPage(projectId: string, page: ICloudProjectsPageParams = {}): Promise<ICloudProjectsPage<ICloudProjectActivityRow>> {
		return parseCloudProjectActivityPage(await this._api.get<unknown>(cloudProjectsPaths.activity(projectId, page)));
	}

	/** Pages on `nextCursor`, never on the row count: the first page can hold more rows than `limit`. */
	async listActivityRows(projectId: string, options: ICloudProjectsListActivityOptions = {}): Promise<readonly ICloudProjectActivityRow[]> {
		const rows: ICloudProjectActivityRow[] = [];
		const seenCursors = new Set<string>();
		let cursor: string | undefined;
		const maxPages = options.maxPages ?? defaultActivityMaxPages;
		for (let pages = 0; pages < maxPages; pages++) {
			const page = await this.listActivityPage(projectId, { limit: options.limit, cursor });
			rows.push(...page.items);
			if (!page.nextCursor || seenCursors.has(page.nextCursor) || (options.maxItems !== undefined && rows.length >= options.maxItems)) {
				break;
			}
			seenCursors.add(page.nextCursor);
			cursor = page.nextCursor;
		}
		return options.maxItems !== undefined ? rows.slice(0, options.maxItems) : rows;
	}

	async listLibraryPage(projectId: string, page: ICloudProjectsPageParams = {}): Promise<ICloudProjectsPage<ICloudProjectLibraryItem>> {
		return parseCloudProjectLibraryPage(await this._api.get<unknown>(cloudProjectsPaths.outputs(projectId, page)));
	}

	//#endregion

	//#region Automations

	async listAutomationDetails(projectId: string): Promise<readonly ICloudProjectAutomationDetails[]> {
		return parseCloudProjectsPage(await this._api.get<unknown>(cloudProjectsPaths.automations(projectId)), ['automations', 'items'], parseCloudProjectAutomationDetails).items;
	}

	async createAutomation(projectId: string, input: ICloudProjectAutomationInput, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectAutomationDetails | undefined> {
		const response = await this._api.write<unknown>(cloudProjectsPaths.automations(projectId), { commandId: this._commandId(options), ...automationBody(input) });
		return parseCloudProjectAutomationDetails(response);
	}

	async updateAutomation(projectId: string, automationId: string, input: ICloudProjectAutomationInput, options?: ICloudProjectsVersionedWriteOptions): Promise<ICloudProjectAutomationDetails | undefined> {
		const response = await this._api.write<unknown>(
			cloudProjectsPaths.automation(projectId, automationId),
			{ commandId: this._commandId(options), ...automationBody(input) },
			{ method: 'PUT', headers: versionHeaders(options) },
		);
		return parseCloudProjectAutomationDetails(response);
	}

	async deleteAutomation(projectId: string, automationId: string, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		await this._api.write(cloudProjectsPaths.automation(projectId, automationId), { commandId: this._commandId(options) }, { method: 'DELETE', headers: versionHeaders(options) });
	}

	async listAutomationRuns(projectId: string, automationId: string): Promise<readonly ICloudProjectAutomationRun[]> {
		return parseCloudProjectsPage(await this._api.get<unknown>(cloudProjectsPaths.automationRuns(projectId, automationId)), ['runs', 'items'], parseCloudProjectAutomationRun).items;
	}

	/** Running an automation is identified by `requestId` rather than `commandId`. */
	async runAutomation(projectId: string, automationId: string, options?: { readonly requestId?: string }): Promise<ICloudProjectAutomationRunResult> {
		const requestId = options?.requestId ?? this._createRequestId();
		const response = await this._api.write<unknown>(cloudProjectsPaths.automationRuns(projectId, automationId), { requestId }, { idField: 'requestId' });
		return parseCloudProjectAutomationRunResult(response, requestId);
	}

	async setAutomationEnabled(projectId: string, automationId: string, enabled: boolean, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		const path = enabled ? cloudProjectsPaths.automationEnable(projectId, automationId) : cloudProjectsPaths.automationDisable(projectId, automationId);
		await this._api.write(path, { commandId: this._commandId(options) });
	}

	async listAutomationProposals(projectId: string): Promise<readonly ICloudProjectAutomationProposal[]> {
		return parseCloudProjectsPage(await this._api.get<unknown>(cloudProjectsPaths.automationProposals(projectId)), ['proposals', 'items'], parseCloudProjectAutomationProposal).items;
	}

	async resolveAutomationProposal(projectId: string, proposalId: string, accept: boolean, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		const path = accept ? cloudProjectsPaths.automationProposalAccept(projectId, proposalId) : cloudProjectsPaths.automationProposalDismiss(projectId, proposalId);
		await this._api.write(path, { commandId: this._commandId(options) });
	}

	//#endregion

	//#region Settings

	async getProjectSettings(projectId: string): Promise<ICloudProjectSettings> {
		return parseCloudProjectSettings(await this._api.get<unknown>(cloudProjectsPaths.projectSettings(projectId)));
	}

	async getWorkerLimit(projectId: string): Promise<ICloudProjectWorkerLimit> {
		return parseCloudProjectWorkerLimit(await this._api.get<unknown>(cloudProjectsPaths.workerLimit(projectId)));
	}

	async setWorkerLimit(projectId: string, workerLimit: number, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		await this._put(cloudProjectsPaths.workerLimit(projectId), { workerLimit }, options);
	}

	async getMemory(projectId: string): Promise<ICloudProjectMemory> {
		return parseCloudProjectMemory(await this._api.get<unknown>(cloudProjectsPaths.memory(projectId)));
	}

	async setMemory(projectId: string, memory: string, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		await this._put(cloudProjectsPaths.memory(projectId), { memory }, options);
	}

	async setRepositoryAutonomy(projectId: string, repositoryId: string, autonomy: string, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		await this._put(cloudProjectsPaths.repositoryAutonomy(projectId, repositoryId), { autonomy }, options);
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
		const body = { commandId: this._commandId(options), stopped: true };
		for (let attempt = 1; ; attempt++) {
			try {
				await this._api.write(cloudProjectsPaths.stop(projectId), body, { method: 'PUT' });
				return;
			} catch (error) {
				if (!(error instanceof CloudProjectsApiError) || error.code !== 'project_stop_incomplete' || attempt >= maxStopAttempts) {
					throw error;
				}
			}
		}
	}

	async resumeProject(projectId: string, options?: ICloudProjectsWriteRequestOptions): Promise<void> {
		await this._put(cloudProjectsPaths.stop(projectId), { stopped: false }, options);
	}

	async getAccountSettings(): Promise<ICloudProjectsAccountSettings> {
		return parseCloudProjectsAccountSettings(await this._api.get<unknown>(cloudProjectsPaths.accountSettings()));
	}

	async setAccountSettings(settings: Omit<ICloudProjectsAccountSettings, 'version'>, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		await this._put(cloudProjectsPaths.accountSettings(), { ...settings }, options);
	}

	private async _put(path: string, body: Readonly<Record<string, unknown>>, options: ICloudProjectsVersionedWriteOptions | undefined): Promise<void> {
		await this._api.write(path, { commandId: this._commandId(options), ...body }, { method: 'PUT', headers: versionHeaders(options) });
	}

	//#endregion

	//#region Account

	async getUserGrant(): Promise<ICloudProjectsUserGrant> {
		return parseCloudProjectsUserGrant(await this._api.get<unknown>(cloudProjectsPaths.userGrant()));
	}

	async listEnvironments(): Promise<readonly ICloudProjectsEnvironment[]> {
		return parseCloudProjectsEnvironments(await this._api.get<unknown>(cloudProjectsPaths.environments()));
	}

	async listCopilotModels(): Promise<readonly ICloudProjectsModel[]> {
		return parseCloudProjectsModels(await this._api.get<unknown>(cloudProjectsPaths.copilotModels()));
	}

	//#endregion

	private _commandId(options: ICloudProjectsWriteRequestOptions | undefined): string {
		return options?.commandId ?? this._createCommandId();
	}
}

function versionHeaders(options: ICloudProjectsVersionedWriteOptions | undefined): Record<string, string> | undefined {
	return options?.version ? { 'If-Match': options.version } : undefined;
}

/** The request body for an automation: the triggers are sent in the service's list form. */
function automationBody(input: ICloudProjectAutomationInput): Record<string, unknown> {
	const { triggers, ...rest } = input;
	return triggers === undefined ? { ...rest } : { ...rest, triggers: serializeCloudProjectAutomationTriggers(triggers) };
}
