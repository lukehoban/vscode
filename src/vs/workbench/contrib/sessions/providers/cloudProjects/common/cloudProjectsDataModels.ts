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

/** The session changed since it was read; re-read it, then retry with a new identifier. Other coded 409s are different refusals. */
export function isCloudProjectsSessionEtagConflict(error: unknown): boolean {
	return error instanceof CloudProjectsApiError && (error.code === 'session_etag_conflict' || (error.status === 409 && !error.code));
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
	/** The repository the session works in; its name is looked up among the project's repositories. */
	readonly repositoryId?: string;
	readonly createdAt?: string;
	readonly updatedAt?: string;
}

/** The sessions of one list, and whether the whole list was read. */
export interface ICloudProjectsWorkerList {
	readonly workers: readonly ICloudProjectSessionSummary[];
	/** False when a page failed or the list was cut short, so counts built from it are lower bounds. */
	readonly complete: boolean;
}

/** Reads a session whose fields are at the top level or nested under `session`; both are accepted. */
export function parseCloudProjectSessionSummary(value: unknown): ICloudProjectSessionSummary | undefined {
	const record = asRecord(value);
	const nested = asRecord(record?.session);
	const field = (key: string): unknown => record?.[key] ?? nested?.[key];
	const sessionId = asString(record?.id) ?? asString(record?.sessionId) ?? asString(nested?.id) ?? asString(nested?.sessionId);
	if (!record || !sessionId) {
		return undefined;
	}
	return {
		sessionId,
		projectId: asString(field('projectId')),
		title: title(field('title')),
		status: asString(field('status')),
		activeTurnId: asString(field('activeTurnId')),
		archived: bool(field('archived')),
		parentSessionId: asString(asRecord(field('navigation'))?.parentSessionId) ?? asString(field('parentSessionId')),
		repositoryId: asRepositoryId(field('repositoryId')),
		createdAt: asString(field('createdAt')),
		updatedAt: asString(field('updatedAt')),
	};
}

/** What Close did: the session is archived, and the issues and pull requests it held were released. */
export interface ICloudProjectSessionClose {
	readonly archived: boolean;
	/** How many items were released; none is not a failure. */
	readonly releasedCount: number;
}

/** Reads the answer to Close: `archived` and `released[]`. */
export function parseCloudProjectSessionClose(value: unknown): ICloudProjectSessionClose {
	const record = typeof value === 'object' && value !== null ? value as { archived?: unknown; released?: unknown } : {};
	return { archived: record.archived !== false, releasedCount: Array.isArray(record.released) ? record.released.length : 0 };
}

/** A turn can still be running after the session is archived, so it must be cancelled explicitly first. */
export function isCloudProjectSessionRunning(session: Pick<ICloudProjectSessionSummary, 'activeTurnId' | 'status'>): boolean {
	return session.activeTurnId !== undefined || session.status === 'running';
}

/** Selects the worker sessions of one coordinator from the sessions of every project. */
export function filterCoordinatorWorkers(sessions: readonly ICloudProjectSessionSummary[], coordinatorSessionId: string): readonly ICloudProjectSessionSummary[] {
	return sessions.filter(session => session.parentSessionId === coordinatorSessionId);
}

/** A session title is 1-200 characters once trimmed; returns `undefined` for anything else. */
export function normalizeCloudProjectSessionTitle(value: string): string | undefined {
	const trimmed = value.trim();
	return trimmed.length >= 1 && trimmed.length <= 200 ? trimmed : undefined;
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
/** How an item is answered: tasks accept (done), decline (won't do) or cancel (dismiss); reviews only decline or cancel. */
export type CloudProjectInboxResponse = 'accept' | 'decline' | 'cancel';

export interface ICloudProjectInboxChoice {
	readonly id: string;
	readonly label: string;
}

/** The input control of a question. Open-ended: an unknown kind cannot be answered here. */
export type CloudProjectInboxQuestionKind = 'text' | 'number' | 'integer' | 'boolean' | 'single-select' | 'multi-select' | 'unknown';

export interface ICloudProjectInboxQuestion {
	readonly id: string;
	readonly kind: CloudProjectInboxQuestionKind;
	readonly title?: string;
	/** The prompt shown to the user. */
	readonly text: string;
	readonly required: boolean;
	readonly choices: readonly ICloudProjectInboxChoice[];
	readonly multiple: boolean;
	/** Whether a typed answer may be given next to (or instead of) the choices. */
	readonly allowFreeformInput: boolean;
	/** The answer to start from; its shape follows the question kind. */
	readonly defaultValue?: CloudProjectInboxQuestionInput;
	/** Bounds a number's value or a text answer's length. */
	readonly minimum?: number;
	readonly maximum?: number;
}

/** Why an item resolved and whether the action behind the answer applied (`effect.status`). */
export interface ICloudProjectInboxResolution {
	readonly reason?: string;
	readonly effectStatus?: string;
}

/** An approve/merge/open action; it only ever carries a GitHub URL for the user to open. */
export interface ICloudProjectInboxAction {
	readonly kind: CloudProjectInboxActionKind;
	readonly url: string;
}

export interface ICloudProjectInboxEntry {
	readonly itemId: string;
	readonly projectId?: string;
	/** The session the item came from, if any. */
	readonly sessionId?: string;
	/** What created the item, such as `session_request`. Open-ended. */
	readonly source?: string;
	readonly kind: CloudProjectInboxKind;
	readonly state: CloudProjectInboxState;
	readonly title: string;
	readonly body?: string;
	/** The identifier of the elicitation request, which a response must echo. */
	readonly requestId?: string;
	readonly questions: readonly ICloudProjectInboxQuestion[];
	/** The choices of the first question. */
	readonly choices: readonly ICloudProjectInboxChoice[];
	/** The kind of request behind the item, such as `permission`. Open-ended. */
	readonly requestKind?: string;
	/** The whole text of the request; absent when the service sent none. */
	readonly requestText?: string;
	/** False when the request text is missing, empty or was cut off, so it cannot be fully shown. */
	readonly requestTextComplete: boolean;
	/** The response being delivered, while an answer is on its way. */
	readonly answering?: string;
	/** Set when the item was released and its answer not delivered, with the service's reason code. */
	readonly released?: { readonly code?: string };
	readonly resolution?: ICloudProjectInboxResolution;
	/** Whether the elicitation was readable; without it no answer controls are offered. */
	readonly answerable: boolean;
	readonly actions: readonly ICloudProjectInboxAction[];
	readonly createdAt?: string;
	readonly snoozedUntil?: string;
	/** The `owner/name` of the repository the item is about, from its subject link. */
	readonly repository?: string;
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

function parseInboxChoices(value: unknown): ICloudProjectInboxChoice[] {
	return parseCloudProjectsList(value, [], entry => {
		if (typeof entry === 'string') {
			const label = sanitizeCloudProjectsText(entry, maxTitleLength);
			return { id: label, label };
		}
		const choice = asRecord(entry);
		const id = asString(choice?.id) ?? asString(choice?.value) ?? asString(choice?.label);
		const label = title(choice?.label) ?? title(choice?.title) ?? id;
		return id && label ? { id, label } : undefined;
	});
}

function parseInboxQuestionKind(value: unknown): CloudProjectInboxQuestionKind {
	return value === 'text' || value === 'number' || value === 'integer' || value === 'boolean' || value === 'single-select' || value === 'multi-select' ? value : 'unknown';
}

function parseInboxQuestion(value: unknown): ICloudProjectInboxQuestion | undefined {
	const record = asRecord(value);
	const id = asString(record?.id);
	if (!record || !id) {
		return undefined;
	}
	const kind = parseInboxQuestionKind(record.kind);
	const choices = parseInboxChoices(record.options ?? record.choices);
	return {
		id,
		kind,
		title: title(record.title),
		text: title(record.message) ?? title(record.question) ?? title(record.text) ?? title(record.header) ?? title(record.title) ?? '',
		required: bool(record.required) ?? false,
		choices,
		multiple: kind === 'multi-select' || (bool(record.multiSelect) ?? bool(record.multiple) ?? false),
		allowFreeformInput: bool(record.allowFreeformInput) ?? false,
		defaultValue: dropUnknownChoices(kind, choices, parseInboxDefaultValue(kind, record.defaultValue ?? record.default)),
		minimum: num(record.minimum ?? record.min),
		maximum: num(record.maximum ?? record.max),
	};
}

/** Keeps a default only when it has the shape the question kind expects; anything else is ignored. */
function parseInboxDefaultValue(kind: CloudProjectInboxQuestionKind, value: unknown): CloudProjectInboxQuestionInput {
	switch (kind) {
		case 'text':
		case 'single-select':
			return typeof value === 'string' ? value : undefined;
		case 'number':
		case 'integer':
			return num(value);
		case 'boolean':
			return typeof value === 'boolean' ? value : undefined;
		case 'multi-select':
			return Array.isArray(value) ? value.filter((entry): entry is string => typeof entry === 'string') : undefined;
		default:
			return undefined;
	}
}

/** A default that names an option the question doesn't have is dropped. */
function dropUnknownChoices(kind: CloudProjectInboxQuestionKind, choices: readonly ICloudProjectInboxChoice[], value: CloudProjectInboxQuestionInput): CloudProjectInboxQuestionInput {
	const known = (id: string) => choices.some(choice => choice.id === id);
	if (kind === 'single-select') {
		return typeof value === 'string' && known(value) ? value : undefined;
	}
	if (kind === 'multi-select' && Array.isArray(value)) {
		const kept = value.filter(known);
		return kept.length > 0 ? kept : undefined;
	}
	return value;
}

/** The starting answers of an item's questions, taken from their default values. */
export function getCloudProjectInboxDefaultInputs(questions: readonly ICloudProjectInboxQuestion[]): Record<string, CloudProjectInboxQuestionInput> {
	const inputs: Record<string, CloudProjectInboxQuestionInput> = {};
	for (const question of questions) {
		if (question.defaultValue !== undefined) {
			inputs[question.id] = question.defaultValue;
		}
	}
	return inputs;
}

/** What a finished write leaves of the person's draft: answers and the reply are cleared independently. */
export type CloudProjectInboxWriteKind = 'answer' | 'accept' | 'decline' | 'cancel' | 'reply' | 'snooze';

export function getCloudProjectInboxDraftClearing(kind: CloudProjectInboxWriteKind): { readonly answers: boolean; readonly reply: boolean } {
	switch (kind) {
		case 'reply':
			return { answers: false, reply: true };
		case 'answer':
		case 'accept':
		case 'decline':
		case 'cancel':
			return { answers: true, reply: false };
		default:
			return { answers: false, reply: false };
	}
}

const maxRequestTextLength = 20_000;

export function parseCloudProjectInboxEntry(value: unknown): ICloudProjectInboxEntry | undefined {
	const record = asRecord(value);
	const itemId = asString(record?.id) ?? asString(record?.itemId);
	if (!record || !itemId) {
		return undefined;
	}
	const request = asRecord(asRecord(record.elicitation)?.request);
	const origin = asRecord(record.origin);
	const rawRequestText = asString(request?.message);
	const requestText = rawRequestText !== undefined ? sanitizeCloudProjectsText(rawRequestText, maxRequestTextLength) : undefined;
	const released = asRecord(record.released);
	const resolution = asRecord(record.resolution);
	const questions = parseCloudProjectsList(request?.questions, [], parseInboxQuestion);
	const choices = questions[0]?.choices ?? parseInboxChoices(record.choices ?? record.options);
	const actions = parseCloudProjectsList(record.actions, [], entry => {
		const action = asRecord(entry);
		const url = sanitizeGitHubUrl(action?.url);
		return url ? { kind: parseInboxActionKind(action?.kind ?? action?.type), url } : undefined;
	});
	for (const link of parseCloudProjectsList(record.links, [], entry => asRecord(asRecord(entry)?.resource))) {
		const url = sanitizeGitHubUrl(link.url);
		if (url && !actions.some(action => action.url === url)) {
			actions.push({ kind: 'open', url });
		}
	}
	const directUrl = sanitizeGitHubUrl(record.url);
	if (directUrl && !actions.some(action => action.url === directUrl)) {
		actions.push({ kind: 'open', url: directUrl });
	}
	return {
		itemId,
		projectId: asString(record.projectId),
		sessionId: asString(origin?.sessionId) ?? asString(record.sessionId),
		source: asString(record.source),
		kind: parseInboxKind(record.kind ?? record.type),
		state: parseInboxState(record.state),
		title: title(record.title) ?? title(record.summary) ?? '',
		body: text(record.body) ?? text(record.text) ?? text(record.prompt),
		requestId: asString(request?.id),
		questions,
		choices,
		requestKind: asString(origin?.requestKind),
		requestText,
		requestTextComplete: rawRequestText !== undefined && rawRequestText.trim().length > 0 && rawRequestText.length <= maxRequestTextLength,
		answering: asString(asRecord(record.answering)?.response),
		released: released ? { code: asString(released.code) } : undefined,
		resolution: resolution ? { reason: asString(resolution.reason), effectStatus: asString(asRecord(resolution.effect)?.status) } : undefined,
		answerable: !!request?.id,
		actions,
		createdAt: asString(record.createdAt),
		snoozedUntil: asString(asRecord(record.snooze)?.until) ?? asString(record.snoozedUntil) ?? asString(record.wakeAt),
		repository: parseCloudProjectsList(record.links, [], entry => asString(asRecord(asRecord(entry)?.resource)?.repository))[0],
	};
}

/** Accepts either a bare item or an envelope that wraps it in `item`. */
export function parseCloudProjectInboxEntryEnvelope(value: unknown): ICloudProjectInboxEntry | undefined {
	return parseCloudProjectInboxEntry(asRecord(value)?.item) ?? parseCloudProjectInboxEntry(value);
}

/** The responses an item accepts. A review is never accepted from here; approving and merging happen on GitHub. */
export function getCloudProjectInboxResponses(entry: Pick<ICloudProjectInboxEntry, 'kind'>): readonly CloudProjectInboxResponse[] {
	return entry.kind === 'review' ? ['decline', 'cancel'] : ['accept', 'decline', 'cancel'];
}

/**
 * Whether a permission request can be allowed: only once its whole text can be shown. A missing or cut-off text
 * leaves Deny and Open Session as the only choices.
 */
export function getCloudProjectInboxPermission(entry: Pick<ICloudProjectInboxEntry, 'requestKind' | 'requestText' | 'requestTextComplete'>): { readonly isPermission: boolean; readonly canAllow: boolean } {
	const isPermission = entry.requestKind === 'permission';
	return { isPermission, canAllow: isPermission && entry.requestTextComplete };
}

/** A reply needs an originating session, and a request raised by a session cannot be replied to. */
export function canReplyToCloudProjectInboxEntry(entry: Pick<ICloudProjectInboxEntry, 'source' | 'sessionId'>): boolean {
	return entry.source !== 'session_request' && !!entry.sessionId;
}

/** The text of a reply: line endings normalized and trimmed, 1-2,000 characters; `undefined` when invalid. */
export function normalizeCloudProjectInboxReply(value: string): string | undefined {
	const normalized = value.replace(/\r\n/gu, '\n').trim();
	if (normalized.length < 1 || normalized.length > 2000 || /[\u0000-\u0008\u000B-\u001F\u007F-\u009F\u2028\u2029\u202A-\u202E\u2066-\u2069]/u.test(normalized)) {
		return undefined;
	}
	return normalized;
}

const maxSnoozeMilliseconds = 30 * 24 * 60 * 60 * 1000;

/** A snooze end is an RFC 3339 instant in the future and within 30 days; `null` clears the snooze. */
export function isValidCloudProjectSnoozeUntil(until: string | null, now: number = Date.now()): boolean {
	if (until === null) {
		return true;
	}
	if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?(Z|[+-]\d{2}:\d{2})$/u.test(until)) {
		return false;
	}
	const time = Date.parse(until);
	return Number.isFinite(time) && time > now && time <= now + maxSnoozeMilliseconds;
}

export type CloudProjectInboxAnswerValue =
	| { readonly kind: 'text'; readonly value: string; readonly freeformValues?: readonly string[] }
	| { readonly kind: 'number'; readonly value: number; readonly freeformValues?: readonly string[] }
	| { readonly kind: 'boolean'; readonly value: boolean; readonly freeformValues?: readonly string[] }
	| { readonly kind: 'selected'; readonly value: string; readonly freeformValues?: readonly string[] }
	| { readonly kind: 'selected-many'; readonly value: readonly string[]; readonly freeformValues?: readonly string[] };

/** The answer to one question, keyed by the question's identifier in a response. */
export type CloudProjectInboxAnswer =
	| { readonly state: 'skipped'; readonly freeformValues?: readonly string[] }
	| { readonly state: 'submitted'; readonly value: CloudProjectInboxAnswerValue };

export type CloudProjectInboxAnswers = Readonly<Record<string, CloudProjectInboxAnswer>>;

/** Answers a question by choosing one of its options. */
export function createCloudProjectInboxSelectedAnswer(questionId: string, choiceId: string): CloudProjectInboxAnswers {
	return { [questionId]: { state: 'submitted', value: { kind: 'selected', value: choiceId } } };
}

/** What the user entered for one question; `undefined` leaves it unanswered. */
export type CloudProjectInboxQuestionInput = string | number | boolean | readonly string[] | undefined;

/**
 * Collects the answers to every question of an item. A required question without a valid value is reported in
 * `missing`; an optional one is skipped. `answers` is `undefined` when the item has no questions.
 */
export function buildCloudProjectInboxAnswers(questions: readonly ICloudProjectInboxQuestion[], inputs: Readonly<Record<string, CloudProjectInboxQuestionInput>>, freeform: Readonly<Record<string, string>> = {}): { readonly answers?: CloudProjectInboxAnswers; readonly missing: readonly string[]; readonly invalid: readonly string[] } {
	if (questions.length === 0) {
		return { missing: [], invalid: [] };
	}
	const answers: Record<string, CloudProjectInboxAnswer> = {};
	const missing: string[] = [];
	const invalid: string[] = [];
	for (const question of questions) {
		const input = inputs[question.id];
		if (question.kind === 'text' && typeof input === 'string' && input.length > maxAnswerTextLength) {
			invalid.push(question.id);
			continue;
		}
		const measured = question.kind === 'text' && typeof input === 'string' && input.trim() ? input.trim().length : (question.kind === 'number' || question.kind === 'integer') && typeof input === 'number' ? input : undefined;
		if (measured !== undefined && !isInLimits(question, measured)) {
			invalid.push(question.id);
			continue;
		}
		const typed = question.allowFreeformInput && (question.kind === 'single-select' || question.kind === 'multi-select') ? freeform[question.id]?.trim() : undefined;
		if (typed && typed.length > maxAnswerTextLength) {
			invalid.push(question.id);
			continue;
		}
		let value = toAnswerValue(question, input);
		if (typed) {
			// A typed text goes with a selection only as freeform values; a single selection then holds the typed text itself.
			value = question.kind === 'multi-select'
				? { kind: 'selected-many', value: value?.kind === 'selected-many' ? value.value : [], freeformValues: [typed] }
				: { kind: 'selected', value: typed, freeformValues: [typed] };
		}
		if (value) {
			answers[question.id] = { state: 'submitted', value };
		} else if (question.required) {
			missing.push(question.id);
		} else {
			answers[question.id] = { state: 'skipped' };
		}
	}
	return { answers, missing, invalid };
}

const maxAnswerTextLength = 4000;
const maxAnswerQuestions = 5;
const maxAnswersBytes = 12_000;

/** Checks answers against the limits of a response: at most 5, 12,000 bytes encoded, and free-form values only where allowed. Returns a problem, or `undefined`. */
export function validateCloudProjectInboxAnswers(answers: CloudProjectInboxAnswers): string | undefined {
	const entries = Object.values(answers);
	if (entries.length > maxAnswerQuestions) {
		return 'An answer covers at most 5 questions.';
	}
	for (const answer of entries) {
		const value = answer.state === 'submitted' ? answer.value : undefined;
		const freeformValues = answer.state === 'submitted' ? answer.value.freeformValues : answer.freeformValues;
		if (freeformValues && (freeformValues.length === 0 || freeformValues.length > 5 || freeformValues.some(text => text.length < 1 || text.length > maxAnswerTextLength) || (value && value.kind !== 'selected' && value.kind !== 'selected-many'))) {
			return 'Free-form values are invalid.';
		}
		if (value?.kind === 'text' && value.value.length > maxAnswerTextLength) {
			return 'A text answer has at most 4,000 characters.';
		}
		if (value?.kind === 'selected-many' && new Set(value.value).size !== value.value.length) {
			return 'Selections must be distinct.';
		}
	}
	return new TextEncoder().encode(JSON.stringify(answers)).length > maxAnswersBytes ? 'The answers are too large.' : undefined;
}

/** `minimum`/`maximum` bound a number's value, or a text answer's length. */
function isInLimits(question: ICloudProjectInboxQuestion, value: number): boolean {
	return (question.minimum === undefined || value >= question.minimum) && (question.maximum === undefined || value <= question.maximum);
}

function toAnswerValue(question: ICloudProjectInboxQuestion, input: CloudProjectInboxQuestionInput): CloudProjectInboxAnswerValue | undefined {
	switch (question.kind) {
		case 'text':
			return typeof input === 'string' && input.trim() ? { kind: 'text', value: input } : undefined;
		case 'number':
		case 'integer':
			return typeof input === 'number' && Number.isFinite(input) && (question.kind === 'number' || Number.isInteger(input)) ? { kind: 'number', value: input } : undefined;
		case 'boolean':
			return typeof input === 'boolean' ? { kind: 'boolean', value: input } : undefined;
		case 'single-select':
			return typeof input === 'string' && question.choices.some(choice => choice.id === input) ? { kind: 'selected', value: input } : undefined;
		case 'multi-select': {
			const chosen = Array.isArray(input) ? input.filter(id => question.choices.some(choice => choice.id === id)) : [];
			return chosen.length > 0 ? { kind: 'selected-many', value: chosen } : undefined;
		}
		default:
			return undefined;
	}
}

export interface ICloudProjectsInboxProjectSummary {
	readonly projectId: string;
	readonly open: number;
	readonly snoozed: number;
	/** When a snoozed item reopens; the project's inbox is re-read then. */
	readonly wakeAt?: string;
	/** Changes whenever the project's inbox changes. */
	readonly version: string;
	readonly updatedAt?: string;
}

export interface ICloudProjectsInboxSummary {
	readonly projects: readonly ICloudProjectsInboxProjectSummary[];
	/** Whether a snooze takes a command identifier. */
	readonly snoozeCommands?: boolean;
	/** Whether "don't ask again" can be offered. */
	readonly seen?: boolean;
}

/** Reads `GET /inbox`; the per-project counts feed the badge. */
export function parseCloudProjectsInboxSummary(value: unknown): ICloudProjectsInboxSummary {
	const record = asRecord(value);
	return {
		snoozeCommands: record?.snoozeCommands === true ? true : undefined,
		seen: record?.seen === true ? true : undefined,
		projects: parseCloudProjectsList(asRecord(value)?.projects, [], entry => {
			const record = asRecord(entry);
			const projectId = asString(record?.projectId);
			if (!record || !projectId) {
				return undefined;
			}
			const version = record.version;
			return {
				projectId,
				open: Math.max(0, num(record.open) ?? 0),
				snoozed: Math.max(0, num(record.snoozed) ?? 0),
				wakeAt: asString(record.wakeAt),
				version: typeof version === 'number' ? String(version) : asString(version) ?? '',
				updatedAt: asString(record.updatedAt),
			};
		}),
	};
}

//#endregion

//#region Settings and account

/** The autonomy levels the service accepts for a project or a repository, from the least to the most autonomous. */
export const cloudProjectAutonomyLevels = ['L1', 'L2', 'L3', 'L4', 'L5'] as const;

/** How far the coordinator may change its own setup. The set is open: other values are kept as they are. */
export const cloudProjectFactoryAutonomyLevels = ['propose', 'tune', 'self_manage'] as const;

export interface ICloudProjectRepositoryAutonomy {
	readonly repositoryId: string;
	readonly fullName?: string;
	/** An autonomy level, or undefined when the repository follows the project. */
	readonly autonomy?: string;
	readonly factoryAutonomy?: string;
	/** What applies to the repository after the project's level is taken into account. */
	readonly effectiveAutonomy?: string;
	readonly effectiveFactoryAutonomy?: string;
	/** Sent back as `If-Match` exactly as read when this repository's autonomy is changed. */
	readonly etag?: string;
}

export interface ICloudProjectSettings {
	readonly stopped: boolean;
	readonly autonomy?: string;
	readonly factoryAutonomy?: string;
	/** The level that applies, which may come from a default when the project has no saved value. */
	readonly effectiveAutonomy?: string;
	readonly effectiveFactoryAutonomy?: string;
	/** Why the project cannot be changed: a sentence or an open set of codes. */
	readonly readOnlyReason?: string;
	readonly workerLimit?: number;
	readonly memory?: string;
	/** Undefined when the service does not report repositories, in which case their autonomy is not offered. */
	readonly repositories: readonly ICloudProjectRepositoryAutonomy[] | undefined;
	/** Sent back as `If-Match` exactly as read when the project's settings are changed. */
	readonly version?: string;
}

export interface ICloudProjectWorkerLimit {
	/** The limit set for the project, or undefined when none is set. */
	readonly workerLimit?: number;
	/** The highest limit accepted, when the service says so. */
	readonly maxWorkerLimit?: number;
	/** The limit that applies when none is set. */
	readonly defaultLimit?: number;
	/** The limit in force, whether set or inherited. */
	readonly effectiveLimit?: number;
	/** Where the effective limit comes from; the set is open. */
	readonly source?: string;
	readonly version?: string;
}

export interface ICloudProjectMemory {
	readonly memory: string;
	/** The most UTF-8 bytes the memory may hold. */
	readonly maxBytes?: number;
	/** Who last updated it: `owner` is the person and `coordinator` is the project's agent; the set is open. */
	readonly updatedBy?: string;
	readonly version?: string;
}

/** How many sessions of a project are running now. */
export interface ICloudProjectRunning {
	readonly running?: number;
	readonly limit?: number;
	/** True when the count may be lower than the real one. */
	readonly partial: boolean;
}

export interface ICloudProjectStopState {
	readonly stopped: boolean;
	readonly stoppedAt?: string;
	readonly updatedAt?: string;
	/** Whether the project's automations are paused by the stop. */
	readonly automationsPaused?: boolean;
	/** Reported by the service as is; it does not decide `stopped`. */
	readonly enforces?: readonly string[];
	readonly version?: string;
}

export interface ICloudProjectsAccountSettings {
	/**
	 * `notSetUp` when the service has no settings for the account yet, `incomplete` when a value or the etag is missing
	 * or unreadable, so that saving could clear what is stored.
	 */
	readonly status: 'ready' | 'notSetUp' | 'incomplete';
	/** The stored autonomy, which an update sends back unchanged. */
	readonly autonomy?: string | null;
	/** The most workers started per day; 0 means none. */
	readonly dailyWorkerCap?: number;
	/** The most items waiting for the person at once. */
	readonly needsYouCap?: number;
	/** Sent back in the body of the update as `expectedETag`. */
	readonly etag?: string;
}

export interface ICloudProjectsUserGrant {
	/** `authenticated`, `none` or `reauthorization_required`; other values are kept and treated as not granted. */
	readonly state: string;
	readonly granted: boolean;
	readonly scopes: readonly string[];
}

export interface ICloudProjectsEnvironment {
	readonly environmentId: string;
	readonly name: string;
	readonly enabled?: boolean;
	/** `user-local`, `user-codespace` or another kind; the set is open. */
	readonly kind?: string;
	/** `online`, `offline` and so on; the set is open. */
	readonly status?: string;
}

export interface ICloudProjectsEnvironments {
	readonly environments: readonly ICloudProjectsEnvironment[];
	/** Sent back as `expectedGeneration` when the enabled environments are changed. */
	readonly generation?: number;
	/** True when the service could not tell the status of the environments. */
	readonly statusUnavailable?: boolean;
}

export interface ICloudProjectsModel {
	readonly modelId: string;
	readonly name: string;
	/** The reasoning efforts the model offers; empty when it does not say. */
	readonly reasoningEfforts: readonly string[];
	readonly category?: string;
	readonly preview?: boolean;
}

function parseVersion(record: Record<string, unknown> | undefined): string | undefined {
	return asString(record?.etag) ?? asString(record?.version);
}

/** A limit that may be a plain number, null (no limit) or an object that holds it. */
function parseLimit(value: unknown): number | undefined {
	return num(value) ?? num(asRecord(value)?.limit);
}

/** Reads a string that may be nested under a record first and sit flat after that. */
function firstString(...values: unknown[]): string | undefined {
	for (const value of values) {
		const text = asString(value);
		if (text !== undefined) {
			return text;
		}
	}
	return undefined;
}

export function parseCloudProjectSettings(value: unknown): ICloudProjectSettings {
	const record = asRecord(value);
	// The service nests the values under `project`; a flat answer is still accepted.
	const project = asRecord(record?.project);
	const effective = asRecord(project?.effective) ?? asRecord(record?.effective);
	const repositories = Array.isArray(record?.repositories)
		? parseCloudProjectsList(record.repositories, [], entry => {
			const repository = asRecord(entry);
			const repositoryId = asRepositoryId(repository?.repositoryId) ?? asRepositoryId(repository?.id);
			const override = asRecord(repository?.override);
			const repositoryEffective = asRecord(repository?.effective);
			return repositoryId ? {
				repositoryId,
				fullName: asString(repository?.fullName),
				autonomy: firstString(override?.autonomy, repository?.autonomy),
				factoryAutonomy: firstString(override?.factoryAutonomy, repository?.factoryAutonomy),
				effectiveAutonomy: firstString(repositoryEffective?.autonomy, repository?.effectiveAutonomy),
				effectiveFactoryAutonomy: firstString(repositoryEffective?.factoryAutonomy, repository?.effectiveFactoryAutonomy),
				etag: parseVersion(override) ?? parseVersion(repository),
			} : undefined;
		})
		: undefined;
	return {
		stopped: bool(record?.stopped) ?? bool(project?.stopped) ?? false,
		autonomy: firstString(project?.autonomy, record?.autonomy),
		factoryAutonomy: firstString(project?.factoryAutonomy, record?.factoryAutonomy),
		effectiveAutonomy: firstString(effective?.autonomy, record?.effectiveAutonomy),
		effectiveFactoryAutonomy: firstString(effective?.factoryAutonomy, record?.effectiveFactoryAutonomy),
		readOnlyReason: asString(record?.readOnlyReason),
		workerLimit: parseLimit(record?.workerLimit),
		memory: text(asRecord(record?.memory)?.text) ?? text(record?.memory),
		repositories,
		version: parseVersion(project) ?? parseVersion(record),
	};
}

export function parseCloudProjectWorkerLimit(value: unknown): ICloudProjectWorkerLimit {
	const record = asRecord(value);
	return {
		workerLimit: num(record?.limit) ?? parseLimit(record?.workerLimit),
		maxWorkerLimit: num(record?.maxLimit) ?? num(record?.maxWorkerLimit),
		defaultLimit: num(record?.default),
		effectiveLimit: num(record?.effective),
		source: asString(record?.source),
		version: parseVersion(record),
	};
}

export function parseCloudProjectMemory(value: unknown): ICloudProjectMemory {
	const record = asRecord(value);
	return { memory: text(record?.text) ?? text(record?.memory) ?? '', maxBytes: num(record?.maxBytes), updatedBy: asString(record?.updatedBy), version: parseVersion(record) };
}

/** Reads the number of running sessions, saying when it is only partial (at least that many). */
export function parseCloudProjectRunning(value: unknown): ICloudProjectRunning {
	const record = asRecord(value);
	const workers = asRecord(record?.concurrentWorkers) ?? asRecord(record?.workers);
	const running = num(workers?.running) ?? num(record?.running) ?? num(record?.runningSessions);
	return { running, limit: num(workers?.limit) ?? num(record?.workerLimit), partial: bool(workers?.partial) ?? bool(record?.partial) ?? false };
}

export function parseCloudProjectStopState(value: unknown): ICloudProjectStopState {
	const record = asRecord(value);
	const enforces = Array.isArray(record?.enforces) ? record.enforces.filter((entry): entry is string => typeof entry === 'string') : undefined;
	return {
		stopped: bool(record?.stopped) ?? false,
		stoppedAt: asString(record?.stoppedAt),
		updatedAt: asString(record?.updatedAt),
		automationsPaused: bool(record?.automationsPaused),
		enforces,
		version: parseVersion(record),
	};
}

/** Reads the answer for the account. The settings are in `settings`; without them nothing is set up yet. */
export function parseCloudProjectsAccountSettings(value: unknown): ICloudProjectsAccountSettings {
	const record = asRecord(value);
	const stored = asRecord(record?.settings);
	if (!stored) {
		return { status: 'notSetUp' };
	}
	const dailyWorkerCap = num(stored.dailyWorkerCap);
	const needsYouCap = num(stored.needsYouCap);
	const etag = parseVersion(record) ?? parseVersion(stored);
	const autonomy = stored.autonomy === null ? null : asString(stored.autonomy);
	const readable = dailyWorkerCap !== undefined && needsYouCap !== undefined && !!etag && (stored.autonomy === undefined || stored.autonomy === null || autonomy !== undefined);
	return { status: readable ? 'ready' : 'incomplete', autonomy, dailyWorkerCap, needsYouCap, etag };
}

export function parseCloudProjectsUserGrant(value: unknown): ICloudProjectsUserGrant {
	const record = asRecord(value);
	const state = asString(record?.state) ?? (bool(record?.granted) ? 'authenticated' : 'none');
	return { state, granted: state === 'authenticated', scopes: stringList(record?.scopes) };
}

export function parseCloudProjectsEnvironments(value: unknown): ICloudProjectsEnvironments {
	const record = asRecord(value);
	const environments = parseCloudProjectsList(value, ['environments', 'items'], entry => {
		const item = asRecord(entry);
		const environmentId = asString(item?.environmentId) ?? asString(item?.id);
		return environmentId ? { environmentId, name: title(item?.name) ?? environmentId, enabled: bool(item?.enabled), kind: asString(item?.kind), status: asString(item?.status) } : undefined;
	});
	return { environments, generation: num(record?.generation), statusUnavailable: bool(record?.statusUnavailable) };
}

export function parseCloudProjectsModels(value: unknown): readonly ICloudProjectsModel[] {
	return parseCloudProjectsList(value, ['models', 'items'], entry => {
		const record = asRecord(entry);
		const modelId = asString(record?.modelId) ?? asString(record?.id);
		const efforts = Array.isArray(record?.reasoningEfforts) ? record.reasoningEfforts.map(asString).filter((effort): effort is string => !!effort) : [];
		return modelId ? { modelId, name: title(record?.name) ?? modelId, reasoningEfforts: efforts, category: asString(record?.category), preview: bool(record?.preview) } : undefined;
	});
}

//#endregion
