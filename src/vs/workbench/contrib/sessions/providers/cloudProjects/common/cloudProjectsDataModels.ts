/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { asRecord, asRepositoryId, asString } from './cloudProjects.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';

//#region Shared parsing helpers

const maxTitleLength = 500;
const maxTextLength = 100_000;

/** Removes control characters and bounds the length of text received from the service or from agents. */
export function sanitizeCloudProjectsText(value: string, maxLength = maxTextLength): string {
	// eslint-disable-next-line no-control-regex
	const cleaned = value.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/gu, '');
	return cleaned.length > maxLength ? cleaned.slice(0, maxLength) : cleaned;
}

function text(value: unknown, maxLength = maxTextLength): string | undefined {
	const raw = asString(value);
	return raw === undefined ? undefined : sanitizeCloudProjectsText(raw, maxLength);
}

function title(value: unknown): string | undefined {
	return text(value, maxTitleLength);
}

function bool(value: unknown): boolean | undefined {
	return typeof value === 'boolean' ? value : undefined;
}

function num(value: unknown): number | undefined {
	return typeof value === 'number' && Number.isFinite(value) ? value : undefined;
}

function stringList(value: unknown): readonly string[] {
	return Array.isArray(value) ? value.flatMap(entry => typeof entry === 'string' ? [sanitizeCloudProjectsText(entry, maxTitleLength)] : []) : [];
}

/**
 * Returns only `https://github.com` links so that service or agent supplied
 * URLs can never be used to open an arbitrary destination.
 */
export function sanitizeGitHubUrl(value: unknown): string | undefined {
	const raw = asString(value);
	if (!raw) {
		return undefined;
	}
	try {
		const url = new URL(raw);
		if (url.protocol !== 'https:' || url.hostname !== 'github.com' || url.username || url.password || url.port) {
			return undefined;
		}
		return url.href;
	} catch {
		return undefined;
	}
}

/** Parses every entry of a list independently, so one malformed entry never drops the whole list. */
export function parseCloudProjectsList<T>(value: unknown, keys: readonly string[], parse: (entry: unknown) => T | undefined): T[] {
	const record = asRecord(value);
	const list = Array.isArray(value) ? value : keys.map(key => record?.[key]).find(Array.isArray);
	if (!Array.isArray(list)) {
		return [];
	}
	return list.flatMap(entry => {
		try {
			const parsed = parse(entry);
			return parsed === undefined ? [] : [parsed];
		} catch {
			return [];
		}
	});
}

export interface ICloudProjectsPage<T> {
	readonly items: readonly T[];
	readonly nextCursor?: string;
}

export function parseCloudProjectsPage<T>(value: unknown, keys: readonly string[], parse: (entry: unknown) => T | undefined): ICloudProjectsPage<T> {
	const nextCursor = asString(asRecord(value)?.nextCursor);
	return { items: parseCloudProjectsList(value, keys, parse), nextCursor: nextCursor || undefined };
}

//#endregion

//#region Errors

/** A 412 means the data changed since it was read; callers must re-read before retrying. */
export function isCloudProjectsPreconditionFailed(error: unknown): boolean {
	return error instanceof CloudProjectsApiError && (error.code === 'precondition_failed' || error.status === 412);
}

/** The service explicitly refused to deliver an inbox answer; the answer was not applied. */
export function isCloudProjectsInboxDeliveryFailed(error: unknown): boolean {
	return error instanceof CloudProjectsApiError && error.code === 'inbox_delivery_failed';
}

/**
 * Chooses the identifier for the next attempt of a write: the same one after an
 * unknown outcome, a fresh one after a definite refusal.
 */
export function nextCloudProjectsCommandId(previousId: string, error: unknown, createId: () => string): string {
	return error instanceof CloudProjectsApiError && error.outcomeUnknown ? previousId : createId();
}

//#endregion

//#region Workers and sessions

export interface ICloudProjectSessionSummary {
	readonly sessionId: string;
	readonly projectId?: string;
	readonly title?: string;
	readonly status?: string;
	readonly activeTurnId?: string;
	readonly archived?: boolean;
	readonly parentSessionId?: string;
	readonly createdAt?: string;
	readonly updatedAt?: string;
}

export function parseCloudProjectSessionSummary(value: unknown): ICloudProjectSessionSummary | undefined {
	const record = asRecord(value);
	const sessionId = asString(record?.sessionId) ?? asString(record?.id);
	if (!record || !sessionId) {
		return undefined;
	}
	return {
		sessionId,
		projectId: asString(record.projectId),
		title: title(record.title),
		status: asString(record.status),
		activeTurnId: asString(record.activeTurnId),
		archived: bool(record.archived),
		parentSessionId: asString(asRecord(record.navigation)?.parentSessionId),
		createdAt: asString(record.createdAt),
		updatedAt: asString(record.updatedAt),
	};
}

/** A turn can still be running after the session is archived, so it must be cancelled explicitly first. */
export function isCloudProjectSessionRunning(session: Pick<ICloudProjectSessionSummary, 'activeTurnId' | 'status'>): boolean {
	return session.activeTurnId !== undefined || session.status === 'running';
}

/** Selects the worker sessions of one coordinator from the sessions of every project. */
export function filterCoordinatorWorkers(sessions: readonly ICloudProjectSessionSummary[], coordinatorSessionId: string): readonly ICloudProjectSessionSummary[] {
	return sessions.filter(session => session.parentSessionId === coordinatorSessionId);
}

export interface ICloudProjectCommandResult {
	readonly commandId: string;
	readonly status?: string;
	readonly sessionId?: string;
	readonly turnId?: string;
}

export function parseCloudProjectCommandResult(value: unknown, commandId: string): ICloudProjectCommandResult {
	const record = asRecord(value);
	return {
		commandId,
		status: asString(record?.status),
		sessionId: asString(record?.sessionId),
		turnId: asString(record?.turnId),
	};
}

//#endregion

//#region Inbox

export type CloudProjectInboxKind = 'question' | 'task' | 'review' | 'unknown';
export type CloudProjectInboxState = 'open' | 'resolved' | 'snoozed' | 'released' | 'unknown';
export type CloudProjectInboxActionKind = 'approve' | 'merge' | 'open';

export interface ICloudProjectInboxChoice {
	readonly id: string;
	readonly label: string;
}

/** An approve/merge/open action; it only ever carries a GitHub URL for the user to open. */
export interface ICloudProjectInboxAction {
	readonly kind: CloudProjectInboxActionKind;
	readonly url: string;
}

export interface ICloudProjectInboxEntry {
	readonly itemId: string;
	readonly projectId?: string;
	readonly sessionId?: string;
	readonly kind: CloudProjectInboxKind;
	readonly state: CloudProjectInboxState;
	readonly title: string;
	readonly body?: string;
	readonly choices: readonly ICloudProjectInboxChoice[];
	readonly actions: readonly ICloudProjectInboxAction[];
	readonly createdAt?: string;
	readonly snoozedUntil?: string;
}

function parseInboxKind(value: unknown): CloudProjectInboxKind {
	return value === 'question' || value === 'task' || value === 'review' ? value : 'unknown';
}

function parseInboxState(value: unknown): CloudProjectInboxState {
	return value === 'open' || value === 'resolved' || value === 'snoozed' || value === 'released' ? value : 'unknown';
}

function parseInboxActionKind(value: unknown): CloudProjectInboxActionKind {
	return value === 'approve' || value === 'merge' ? value : 'open';
}

export function parseCloudProjectInboxEntry(value: unknown): ICloudProjectInboxEntry | undefined {
	const record = asRecord(value);
	const itemId = asString(record?.itemId) ?? asString(record?.id);
	if (!record || !itemId) {
		return undefined;
	}
	const choices = parseCloudProjectsList(record.choices ?? record.options, [], entry => {
		if (typeof entry === 'string') {
			const label = sanitizeCloudProjectsText(entry, maxTitleLength);
			return { id: label, label };
		}
		const choice = asRecord(entry);
		const id = asString(choice?.id) ?? asString(choice?.value);
		const label = title(choice?.label) ?? title(choice?.title) ?? id;
		return id && label ? { id, label } : undefined;
	});
	const actions = parseCloudProjectsList(record.actions, [], entry => {
		const action = asRecord(entry);
		const url = sanitizeGitHubUrl(action?.url);
		return url ? { kind: parseInboxActionKind(action?.kind ?? action?.type), url } : undefined;
	});
	const directUrl = sanitizeGitHubUrl(record.url);
	if (directUrl && !actions.some(action => action.url === directUrl)) {
		actions.push({ kind: 'open', url: directUrl });
	}
	return {
		itemId,
		projectId: asString(record.projectId),
		sessionId: asString(record.sessionId),
		kind: parseInboxKind(record.kind ?? record.type),
		state: parseInboxState(record.state),
		title: title(record.title) ?? title(record.summary) ?? '',
		body: text(record.body) ?? text(record.text) ?? text(record.prompt),
		choices,
		actions,
		createdAt: asString(record.createdAt),
		snoozedUntil: asString(record.snoozedUntil),
	};
}

/** Accepts either a bare item or an envelope that wraps it in `item`. */
export function parseCloudProjectInboxEntryEnvelope(value: unknown): ICloudProjectInboxEntry | undefined {
	return parseCloudProjectInboxEntry(asRecord(value)?.item) ?? parseCloudProjectInboxEntry(value);
}

//#endregion

//#region Overview and library

export interface ICloudProjectLinkedItem {
	readonly kind: 'issue' | 'pullRequest';
	readonly url: string;
	readonly title?: string;
	readonly number?: number;
	readonly repository?: string;
}

export interface ICloudProjectActivityRow {
	readonly activityId: string;
	readonly kind?: string;
	readonly text: string;
	readonly sessionId?: string;
	readonly createdAt?: string;
	readonly links: readonly ICloudProjectLinkedItem[];
}

function parseLinkedItem(value: unknown): ICloudProjectLinkedItem | undefined {
	const record = asRecord(value);
	const url = sanitizeGitHubUrl(record?.url);
	if (!record || !url) {
		return undefined;
	}
	const kindText = asString(record.kind) ?? asString(record.type);
	const isPullRequest = kindText === 'pullRequest' || kindText === 'pull_request' || kindText === 'pr' || /\/pull\/\d+/u.test(url);
	return { kind: isPullRequest ? 'pullRequest' : 'issue', url, title: title(record.title), number: num(record.number), repository: title(record.repository) };
}

export function parseCloudProjectActivityRow(value: unknown): ICloudProjectActivityRow | undefined {
	const record = asRecord(value);
	const activityId = asString(record?.activityId) ?? asString(record?.id);
	const rowText = text(record?.text) ?? text(record?.summary) ?? title(record?.title);
	if (!record || !activityId || rowText === undefined) {
		return undefined;
	}
	const links = parseCloudProjectsList(record.links ?? record.linked, ['items'], parseLinkedItem);
	for (const key of ['issues', 'pullRequests'] as const) {
		for (const link of parseCloudProjectsList(record[key], [], parseLinkedItem)) {
			links.push({ ...link, kind: key === 'issues' ? 'issue' : 'pullRequest' });
		}
	}
	return { activityId, kind: asString(record.kind) ?? asString(record.type), text: rowText, sessionId: asString(record.sessionId), createdAt: asString(record.createdAt), links };
}

export function parseCloudProjectActivityPage(value: unknown): ICloudProjectsPage<ICloudProjectActivityRow> {
	return parseCloudProjectsPage(value, ['activity', 'items', 'rows'], parseCloudProjectActivityRow);
}

export interface ICloudProjectLibraryItem {
	readonly id: string;
	readonly kind: 'output' | 'artifact';
	readonly title: string;
	readonly url?: string;
	readonly contentType?: string;
	readonly bytes?: number;
	readonly sessionId?: string;
	readonly createdAt?: string;
}

function parseLibraryItem(defaultKind: 'output' | 'artifact'): (value: unknown) => ICloudProjectLibraryItem | undefined {
	return value => {
		const record = asRecord(value);
		const id = asString(record?.outputId) ?? asString(record?.artifactId) ?? asString(record?.id);
		if (!record || !id) {
			return undefined;
		}
		const kindText = asString(record.kind) ?? asString(record.type);
		return {
			id,
			kind: kindText === 'artifact' ? 'artifact' : kindText === 'output' ? 'output' : defaultKind,
			title: title(record.title) ?? title(record.name) ?? id,
			url: sanitizeGitHubUrl(record.url),
			contentType: asString(record.contentType),
			bytes: num(record.bytes) ?? num(record.size),
			sessionId: asString(record.sessionId),
			createdAt: asString(record.createdAt),
		};
	};
}

/** Reads a library response that holds outputs and artifacts either in separate lists or in one mixed list. */
export function parseCloudProjectLibraryPage(value: unknown): ICloudProjectsPage<ICloudProjectLibraryItem> {
	const mixed = parseCloudProjectsList(value, ['items'], parseLibraryItem('output'));
	const outputs = parseCloudProjectsList(value, ['outputs'], parseLibraryItem('output'));
	const artifacts = parseCloudProjectsList(value, ['artifacts'], parseLibraryItem('artifact'));
	return { items: [...mixed, ...outputs, ...artifacts], nextCursor: asString(asRecord(value)?.nextCursor) || undefined };
}

//#endregion

//#region Automations

/** A way an automation starts: on a cron schedule, or on an event the service names. */
export type CloudProjectAutomationTrigger =
	| { readonly kind: 'schedule'; readonly cron: string }
	| { readonly kind: 'event'; readonly event: string };

export interface ICloudProjectAutomationDetails {
	readonly automationId: string;
	readonly name: string;
	readonly enabled: boolean;
	/** The cron expression of the first schedule trigger, when there is one. */
	readonly schedule?: string;
	readonly triggers: readonly CloudProjectAutomationTrigger[];
	readonly prompt?: string;
	readonly repositoryIds: readonly string[];
	readonly lastRunAt?: string;
	readonly lastRunStatus?: string;
	readonly nextRunAt?: string;
	/** The version the service reported, which a later update sends back to detect concurrent changes. */
	readonly version?: string;
}

export interface ICloudProjectAutomationInput {
	readonly name: string;
	readonly prompt: string;
	readonly triggers?: readonly CloudProjectAutomationTrigger[];
	readonly repositoryIds?: readonly string[];
	readonly enabled?: boolean;
}

/** One field an automation proposal would change. A missing `before` means the field is new. */
export interface ICloudProjectAutomationChange {
	readonly field: string;
	readonly before?: string;
	readonly after?: string;
}

export interface ICloudProjectAutomationProposal {
	readonly proposalId: string;
	readonly name: string;
	/** The automation an update or removal applies to; absent for a new automation. */
	readonly automationId?: string;
	readonly kind: 'create' | 'update' | 'delete';
	readonly schedule?: string;
	readonly triggers: readonly CloudProjectAutomationTrigger[];
	readonly prompt?: string;
	/** The changes as the service describes them. Empty when the service sends only the proposed values. */
	readonly changes: readonly ICloudProjectAutomationChange[];
	/** Whether the service reserves the decision for a person. */
	readonly requiresPerson: boolean;
	readonly createdAt?: string;
}

export interface ICloudProjectAutomationRunResult {
	readonly requestId: string;
	readonly runId?: string;
	readonly sessionId?: string;
	readonly status?: string;
}

/** One past run of an automation. */
export interface ICloudProjectAutomationRun {
	readonly runId: string;
	readonly status: string;
	readonly startedAt?: string;
	readonly finishedAt?: string;
	readonly sessionId?: string;
	readonly trigger?: string;
}

function parseTrigger(value: unknown, eventKey?: string): CloudProjectAutomationTrigger | undefined {
	if (typeof value === 'string') {
		const label = sanitizeCloudProjectsText(value, maxTitleLength);
		return label ? { kind: 'event', event: label } : undefined;
	}
	const record = asRecord(value);
	if (!record) {
		return undefined;
	}
	const cron = title(record.cron) ?? title(record.schedule) ?? title(record.expression);
	const rawType = title(record.type);
	const type = (rawType === 'event' ? title(record.event) : undefined) ?? rawType ?? title(record.event) ?? eventKey;
	if (cron && (type === undefined || type === 'schedule' || type === 'cron')) {
		return { kind: 'schedule', cron };
	}
	return type ? { kind: 'event', event: type } : undefined;
}

function parseTriggers(record: Record<string, unknown>): readonly CloudProjectAutomationTrigger[] {
	const raw = record.triggers;
	const triggers: CloudProjectAutomationTrigger[] = [];
	if (Array.isArray(raw)) {
		triggers.push(...raw.flatMap(entry => parseTrigger(entry) ?? []));
	} else if (asRecord(raw)) {
		triggers.push(...Object.entries(raw as Record<string, unknown>).flatMap(([key, entry]) => parseTrigger(entry, key) ?? []));
	}
	if (!triggers.some(trigger => trigger.kind === 'schedule')) {
		const schedule = title(record.schedule) ?? title(asRecord(record.schedule)?.cron);
		if (schedule) {
			triggers.unshift({ kind: 'schedule', cron: schedule });
		}
	}
	return triggers;
}

function firstCron(triggers: readonly CloudProjectAutomationTrigger[]): string | undefined {
	const schedule = triggers.find(trigger => trigger.kind === 'schedule');
	return schedule?.kind === 'schedule' ? schedule.cron : undefined;
}

export function serializeCloudProjectAutomationTriggers(triggers: readonly CloudProjectAutomationTrigger[]): readonly ({ readonly type: string; readonly cron?: string; readonly event?: string })[] {
	return triggers.map(trigger => trigger.kind === 'schedule' ? { type: 'schedule', cron: trigger.cron } : { type: 'event', event: trigger.event });
}

export function parseCloudProjectAutomationDetails(value: unknown): ICloudProjectAutomationDetails | undefined {
	const record = asRecord(value);
	const automationId = asString(record?.automationId) ?? asString(record?.id);
	const name = title(record?.name);
	if (!record || !automationId || name === undefined) {
		return undefined;
	}
	const triggers = parseTriggers(record);
	return {
		automationId,
		name,
		enabled: bool(record.enabled) ?? record.status === 'enabled',
		schedule: firstCron(triggers),
		triggers,
		prompt: text(record.prompt),
		repositoryIds: Array.isArray(record.repositoryIds) ? record.repositoryIds.flatMap(id => asRepositoryId(id) ?? []) : [],
		lastRunAt: asString(record.lastRunAt),
		lastRunStatus: asString(record.lastRunStatus),
		nextRunAt: asString(record.nextRunAt),
		version: asString(record.version) ?? asString(record.etag),
	};
}

function parseChange(value: unknown): ICloudProjectAutomationChange | undefined {
	const record = asRecord(value);
	const field = title(record?.field) ?? title(record?.path);
	if (!record || !field) {
		return undefined;
	}
	const display = (entry: unknown): string | undefined => typeof entry === 'string' ? text(entry) : entry === undefined || entry === null ? undefined : text(JSON.stringify(entry));
	return { field, before: display(record.before ?? record.old), after: display(record.after ?? record.new) };
}

export function parseCloudProjectAutomationProposal(value: unknown): ICloudProjectAutomationProposal | undefined {
	const record = asRecord(value);
	const proposalId = asString(record?.proposalId) ?? asString(record?.id);
	const name = title(record?.name) ?? title(record?.title);
	if (!record || !proposalId || name === undefined) {
		return undefined;
	}
	const automationId = asString(record.automationId);
	const kind = record.kind === 'delete' || record.kind === 'update' || record.kind === 'create' ? record.kind : automationId ? 'update' : 'create';
	const triggers = parseTriggers(record);
	const changes = Array.isArray(record.changes) ? record.changes.flatMap(change => parseChange(change) ?? []) : Array.isArray(record.diff) ? record.diff.flatMap(change => parseChange(change) ?? []) : [];
	return {
		proposalId,
		name,
		automationId,
		kind,
		schedule: firstCron(triggers),
		triggers,
		prompt: text(record.prompt),
		changes,
		requiresPerson: record.requiresPerson === true || record.personOnly === true,
		createdAt: asString(record.createdAt),
	};
}

export function parseCloudProjectAutomationRunResult(value: unknown, requestId: string): ICloudProjectAutomationRunResult {
	const record = asRecord(value);
	return { requestId, runId: asString(record?.runId), sessionId: asString(record?.sessionId), status: asString(record?.status) };
}

export function parseCloudProjectAutomationRun(value: unknown): ICloudProjectAutomationRun | undefined {
	const record = asRecord(value);
	const runId = asString(record?.runId) ?? asString(record?.id);
	if (!record || !runId) {
		return undefined;
	}
	return {
		runId,
		status: title(record.status) ?? 'unknown',
		startedAt: asString(record.startedAt) ?? asString(record.createdAt),
		finishedAt: asString(record.finishedAt) ?? asString(record.completedAt),
		sessionId: asString(record.sessionId),
		trigger: title(record.trigger),
	};
}

//#endregion

//#region Settings and account

export interface ICloudProjectRepositoryAutonomy {
	readonly repositoryId: string;
	readonly fullName?: string;
	readonly autonomy: string;
}

export interface ICloudProjectSettings {
	readonly stopped: boolean;
	readonly workerLimit?: number;
	readonly memory?: string;
	readonly repositories: readonly ICloudProjectRepositoryAutonomy[];
	/** Opaque version used for optimistic concurrency, if the service supplies one. */
	readonly version?: string;
}

export interface ICloudProjectWorkerLimit {
	readonly workerLimit?: number;
	readonly maxWorkerLimit?: number;
	readonly version?: string;
}

export interface ICloudProjectMemory {
	readonly memory: string;
	readonly version?: string;
}

export interface ICloudProjectStopState {
	readonly stopped: boolean;
	readonly stoppedAt?: string;
}

export interface ICloudProjectsAccountSettings {
	readonly defaultModelId?: string;
	readonly defaultEnvironmentId?: string;
	readonly version?: string;
}

export interface ICloudProjectsUserGrant {
	readonly granted: boolean;
	readonly scopes: readonly string[];
}

export interface ICloudProjectsEnvironment {
	readonly environmentId: string;
	readonly name: string;
}

export interface ICloudProjectsModel {
	readonly modelId: string;
	readonly name: string;
}

function parseVersion(record: Record<string, unknown> | undefined): string | undefined {
	return asString(record?.version) ?? asString(record?.etag);
}

export function parseCloudProjectSettings(value: unknown): ICloudProjectSettings {
	const record = asRecord(value);
	const repositories = parseCloudProjectsList(record?.repositories, ['repositories'], entry => {
		const repository = asRecord(entry);
		const repositoryId = asRepositoryId(repository?.repositoryId);
		const autonomy = asString(repository?.autonomy);
		return repositoryId && autonomy ? { repositoryId, fullName: asString(repository?.fullName), autonomy } : undefined;
	});
	return {
		stopped: bool(record?.stopped) ?? false,
		workerLimit: num(record?.workerLimit),
		memory: text(record?.memory),
		repositories,
		version: parseVersion(record),
	};
}

export function parseCloudProjectWorkerLimit(value: unknown): ICloudProjectWorkerLimit {
	const record = asRecord(value);
	return { workerLimit: num(record?.workerLimit), maxWorkerLimit: num(record?.maxWorkerLimit) ?? num(record?.max), version: parseVersion(record) };
}

export function parseCloudProjectMemory(value: unknown): ICloudProjectMemory {
	const record = asRecord(value);
	return { memory: text(record?.memory) ?? text(record?.content) ?? '', version: parseVersion(record) };
}

export function parseCloudProjectStopState(value: unknown): ICloudProjectStopState {
	const record = asRecord(value);
	return { stopped: bool(record?.stopped) ?? false, stoppedAt: asString(record?.stoppedAt) };
}

export function parseCloudProjectsAccountSettings(value: unknown): ICloudProjectsAccountSettings {
	const record = asRecord(value);
	return {
		defaultModelId: asString(record?.defaultModelId) ?? asString(record?.defaultModel),
		defaultEnvironmentId: asString(record?.defaultEnvironmentId) ?? asString(record?.defaultEnvironment),
		version: parseVersion(record),
	};
}

export function parseCloudProjectsUserGrant(value: unknown): ICloudProjectsUserGrant {
	const record = asRecord(value);
	return { granted: bool(record?.granted) ?? false, scopes: stringList(record?.scopes) };
}

export function parseCloudProjectsEnvironments(value: unknown): readonly ICloudProjectsEnvironment[] {
	return parseCloudProjectsList(value, ['environments', 'items'], entry => {
		const record = asRecord(entry);
		const environmentId = asString(record?.environmentId) ?? asString(record?.id);
		return environmentId ? { environmentId, name: title(record?.name) ?? environmentId } : undefined;
	});
}

export function parseCloudProjectsModels(value: unknown): readonly ICloudProjectsModel[] {
	return parseCloudProjectsList(value, ['models', 'items'], entry => {
		const record = asRecord(entry);
		const modelId = asString(record?.modelId) ?? asString(record?.id);
		return modelId ? { modelId, name: title(record?.name) ?? modelId } : undefined;
	});
}

//#endregion
