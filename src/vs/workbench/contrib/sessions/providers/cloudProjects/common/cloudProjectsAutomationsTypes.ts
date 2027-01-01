/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { asRecord, asRepositoryId, asString } from './cloudProjects.js';
import { sanitizeCloudProjectsText } from './cloudProjectsDataModels.js';

/** Enumerations from the service are open: every `state`, `outcome` and similar field may hold a value not listed here. */
export type CloudProjectAutomationTrigger =
	| { readonly kind: 'schedule'; readonly cron: string; readonly raw?: unknown }
	/** `event` joins the event and its action with a dot, for example `pull_request.opened`. `filters` are the other fields, such as `merged`. */
	| { readonly kind: 'event'; readonly event: string; readonly filters?: Readonly<Record<string, unknown>>; readonly raw?: unknown }
	/** A trigger this client cannot read. It is kept as it is, so saving the other triggers does not delete it. */
	| { readonly kind: 'other'; readonly raw: unknown };

export interface ICloudProjectAutomationLastRun {
	readonly state: string;
	readonly outcome?: string;
	readonly source?: string;
	readonly createdAt?: string;
	readonly updatedAt?: string;
}

export interface ICloudProjectAutomation {
	readonly repositoryId: string;
	readonly automationId: string;
	readonly name: string;
	readonly enabled: boolean;
	/** Sent back with a change so the service can refuse it when the automation changed in the meantime. */
	readonly generation: number;
	readonly revisionId: string;
	readonly triggers: readonly CloudProjectAutomationTrigger[];
	readonly activeRuns: { readonly running: number; readonly queued: number; /** Whether the counts are complete; when false they are lower bounds. */ readonly complete: boolean };
	readonly lastRun?: ICloudProjectAutomationLastRun;
	/** The tags a person put on the automation; tags the service uses for its own bookkeeping are left out. */
	readonly tags: readonly string[];
	readonly modelId?: string;
	/** The project that owns the automation, when the service says. */
	readonly projectId?: string;
	/** The numeric GitHub user id of whoever created it, as text. */
	readonly creatorId?: string;
}

export interface ICloudProjectAutomationList {
	readonly automations: readonly ICloudProjectAutomation[];
	/** Whether some repositories could not be read, so the list is incomplete. */
	readonly partial: boolean;
	/** `false` when the service as a whole is not running automations, which also rules out running one by hand. */
	readonly executionEnabled: boolean;
}

export interface ICloudProjectAutomationDetails {
	readonly automation: ICloudProjectAutomation;
	/** Never log this: the prompt of an automation is private. */
	readonly prompt?: string;
	readonly modelId?: string;
	readonly reasoningEffort?: string;
	readonly scheduleStartsAt?: string;
	readonly scheduleHealth?: string;
	readonly pausedBy?: string;
	readonly executionEnabled: boolean;
}

export interface ICloudProjectAutomationRun {
	readonly runId: string;
	readonly automationId: string;
	readonly revisionId: string;
	readonly sessionId?: string;
	readonly state: string;
	/** Absent while the run is still active. */
	readonly outcome?: string;
	readonly origin: string;
	readonly item?: { readonly kind: string; readonly number: string };
	readonly createdAt?: string;
	readonly updatedAt?: string;
	readonly code?: string;
	/** A snake_case word for the service's own use; it is never shown. */
	readonly codeDetail?: string;
	readonly startFailureMessage?: string;
	readonly blockedGuidance?: string;
	/** Set when a later run took over from this one. */
	readonly retriedBy?: string;
}

/** Something a run produced. Only the fields this client can show are read; the text and title are untrusted. */
export interface ICloudProjectAutomationRunOutput {
	readonly kind?: string;
	readonly title: string;
	readonly url?: string;
	readonly text?: string;
}

export interface ICloudProjectAutomationRunsPage {
	readonly runs: readonly ICloudProjectAutomationRun[];
	/** `false` when the history stopped early and more exists. */
	readonly exhausted: boolean;
}

export interface ICloudProjectAutomationStopResult {
	readonly status: string;
	readonly phase: string;
}

export interface ICloudProjectAutomationGate {
	readonly state: string;
	readonly outcome?: string;
	readonly metricName?: string;
}

export interface ICloudProjectAutomationProposal {
	readonly proposalId: string;
	readonly repositoryId: string;
	/** Empty when the proposal creates a new automation. */
	readonly automationId: string;
	readonly name?: string;
	readonly reason?: string;
	readonly state: string;
	/** Exactly as received, quotes included: it is sent back to dismiss the proposal. */
	readonly etag: string;
	readonly isNew: boolean;
	readonly conflictCode?: string;
	readonly gate?: ICloudProjectAutomationGate;
}

export interface ICloudProjectAutomationProposalList {
	readonly proposals: readonly ICloudProjectAutomationProposal[];
	readonly partial: boolean;
}

/** One side of a changed field. `text` is `undefined` when that side could not be read in full. */
export interface ICloudProjectAutomationProposalChange {
	readonly field: string;
	readonly before: string | undefined;
	readonly after: string | undefined;
	/** Whether both sides are declared JSON, the only case in which they may be parsed. */
	readonly json?: boolean;
}

export interface ICloudProjectAutomationProposalDetail {
	/** Whether a value was left out because the proposal is larger than what is read, so it can be seen on GitHub only. */
	readonly truncated?: boolean;
	readonly proposal: ICloudProjectAutomationProposal;
	/** Whether the service could compare the proposal with the automation as it is now. */
	readonly comparisonComplete: boolean;
	readonly changes: readonly ICloudProjectAutomationProposalChange[];
}

/** The values entered to create or edit an automation. */
export interface ICloudProjectAutomationInput {
	readonly name: string;
	readonly prompt: string;
	readonly triggers: readonly CloudProjectAutomationTrigger[];
	readonly repositoryId: string;
	readonly enabled: boolean;
	/** Left out to keep what the automation has. An empty string clears it, and clearing the model clears the reasoning effort too. */
	readonly modelId?: string;
	readonly reasoningEffort?: string;
}

const maxName = 500;
const projectTagPrefix = 'project:';

/** Tags starting with the service's own prefix are bookkeeping, not something to show. */
export function isVisibleAutomationTag(tag: string): boolean {
	return !tag.startsWith(projectTagPrefix);
}

function text(value: unknown, maxLength = 100_000): string | undefined {
	const raw = asString(value);
	return raw === undefined ? undefined : sanitizeCloudProjectsText(raw, maxLength);
}

function count(value: unknown): number {
	return typeof value === 'number' && Number.isFinite(value) ? value : 0;
}

function parseTrigger(value: unknown): CloudProjectAutomationTrigger | undefined {
	const record = asRecord(value);
	if (!record) {
		return { kind: 'other', raw: value };
	}
	const event = text(record.event, maxName) ?? text(record.type, maxName) ?? text(record.kind, maxName);
	const cron = text(record.cron, maxName) ?? text(record.expression, maxName) ?? text(asRecord(record.schedule)?.cron, maxName);
	if (cron && (!event || event === 'cron')) {
		return { kind: 'schedule', cron, raw: value };
	}
	if (!event) {
		return { kind: 'other', raw: value };
	}
	const { event: _event, type: _type, kind: _kind, ...filters } = record;
	return { kind: 'event', event, filters, raw: value };
}

export function parseCloudProjectAutomation(value: unknown): ICloudProjectAutomation | undefined {
	const record = asRecord(value);
	const automationId = asString(record?.id);
	const repositoryId = asRepositoryId(record?.repositoryId);
	const name = text(record?.name, maxName);
	if (!record || !automationId || !repositoryId || name === undefined) {
		return undefined;
	}
	const lastRun = asRecord(record.lastRun);
	const activeRuns = asRecord(record.activeRuns);
	return {
		repositoryId,
		automationId,
		name,
		enabled: record.enabled === true,
		generation: typeof record.generation === 'number' ? record.generation : 1,
		revisionId: asString(record.activeRevisionId) ?? asString(record.revisionId) ?? '',
		triggers: Array.isArray(record.triggers) ? record.triggers.flatMap(trigger => parseTrigger(trigger) ?? []) : [],
		activeRuns: { running: count(activeRuns?.running), queued: count(activeRuns?.queued), complete: activeRuns?.complete !== false },
		lastRun: lastRun && asString(lastRun.state) !== undefined ? {
			state: asString(lastRun.state)!,
			outcome: asString(lastRun.outcome),
			source: asString(lastRun.source),
			createdAt: asString(lastRun.createdAt),
			updatedAt: asString(lastRun.updatedAt),
		} : undefined,
		modelId: text(record.modelId, maxName) || undefined,
		projectId: text(record.projectId, maxName) || undefined,
		creatorId: typeof record.creatorId === 'number' ? String(record.creatorId) : text(record.creatorId, maxName) || undefined,
		tags: Array.isArray(record.tags) ? record.tags.flatMap(tag => typeof tag === 'string' && isVisibleAutomationTag(tag) ? [sanitizeCloudProjectsText(tag, maxName)] : []) : [],
	};
}

export function parseCloudProjectAutomationDetails(value: unknown): ICloudProjectAutomationDetails | undefined {
	const record = asRecord(value);
	const automation = parseCloudProjectAutomation(record?.definition);
	if (!record || !automation) {
		return undefined;
	}
	return {
		automation,
		prompt: text(asRecord(record.revision)?.prompt),
		modelId: text(asRecord(record.revision)?.modelId, maxName) || undefined,
		reasoningEffort: text(asRecord(record.revision)?.reasoningEffort, maxName) || undefined,
		scheduleStartsAt: asString(record.scheduleStartsAt),
		scheduleHealth: text(record.scheduleHealth, maxName),
		pausedBy: text(record.pausedBy, maxName),
		executionEnabled: record.executionEnabled !== false,
	};
}

export function parseCloudProjectAutomationRun(value: unknown): ICloudProjectAutomationRun | undefined {
	const record = asRecord(value);
	const runId = asString(record?.id);
	const state = asString(record?.state);
	if (!record || !runId || state === undefined) {
		return undefined;
	}
	const item = asRecord(record.item);
	const number = typeof item?.number === 'number' ? String(item.number) : asString(item?.number);
	return {
		runId,
		automationId: asString(record.definitionId) ?? '',
		revisionId: asString(record.revisionId) ?? '',
		sessionId: asString(record.sessionId),
		state,
		outcome: asString(record.outcome),
		origin: asString(asRecord(record.origin)?.kind) ?? 'unknown',
		item: item && asString(item.kind) && number ? { kind: asString(item.kind)!, number } : undefined,
		createdAt: asString(record.createdAt),
		updatedAt: asString(record.updatedAt),
		code: text(record.code, maxName),
		codeDetail: text(record.codeDetail, maxName),
		startFailureMessage: text(asRecord(record.startFailure)?.message, 1000) || undefined,
		blockedGuidance: text(asRecord(record.blocked)?.guidance, 1000) || undefined,
		retriedBy: record.retriedBy ? text(record.retriedBy, maxName) ?? text(asRecord(record.retriedBy)?.id, maxName) ?? 'retried' : undefined,
	};
}

const maxRunOutputs = 50;

/** Reads the outputs of a run. A body without an `items` list is not an answer, so it is `undefined` rather than "no outputs". */
export function parseCloudProjectAutomationRunOutputs(value: unknown): { readonly outputs: readonly ICloudProjectAutomationRunOutput[]; readonly truncated: boolean } | undefined {
	const body = asRecord(value);
	const items = body?.items;
	if (!Array.isArray(items)) {
		return undefined;
	}
	// A next cursor or a partial answer means the list is not everything, even when it is short.
	const paged = !!asString(body?.nextCursor) || body?.partial === true || body?.complete === false;
	const outputs = items.flatMap((item): ICloudProjectAutomationRunOutput[] => {
		const record = asRecord(item);
		const title = text(record?.title, maxName) ?? text(record?.name, maxName);
		const url = asString(record?.url);
		const body = text(record?.text, 2000) ?? text(record?.summary, 2000);
		if (!record || (!title && !url && !body)) {
			return [];
		}
		return [{ kind: text(record.kind, 100) ?? text(record.type, 100), title: title ?? url ?? '', url: url && /^https:\/\//i.test(url) ? url : undefined, text: body }];
	});
	return { outputs: outputs.slice(0, maxRunOutputs), truncated: paged || outputs.length > maxRunOutputs };
}

export function parseCloudProjectAutomationStopResult(value: unknown): ICloudProjectAutomationStopResult {
	const record = asRecord(value);
	return { status: asString(record?.status) ?? 'unknown', phase: asString(record?.phase) ?? 'uncertain' };
}

export function parseCloudProjectAutomationProposal(value: unknown): ICloudProjectAutomationProposal | undefined {
	const record = asRecord(value);
	const proposalId = asString(record?.id);
	const repositoryId = asRepositoryId(record?.repositoryId);
	const etag = asString(record?.etag);
	if (!record || !proposalId || !repositoryId || etag === undefined) {
		return undefined;
	}
	const gate = asRecord(record.gate);
	return {
		proposalId,
		repositoryId,
		automationId: asString(record.automationId) ?? '',
		name: text(asRecord(record.proposed)?.name, maxName),
		reason: text(record.reason),
		state: asString(record.state) ?? 'pending',
		etag,
		isNew: record.expectedGeneration === 0,
		conflictCode: asString(record.conflictCode),
		gate: gate && asString(gate.state) ? { state: asString(gate.state)!, outcome: asString(gate.outcome), metricName: text(asRecord(gate.metric)?.name, maxName) } : undefined,
	};
}

/** Removes the service's own `project:` tags, and reports `undefined` when nothing else remains to show. */
function stripBookkeepingTags(value: string | undefined): string | undefined {
	if (value === undefined) {
		return undefined;
	}
	try {
		const parsed: unknown = JSON.parse(value);
		if (Array.isArray(parsed)) {
			return JSON.stringify(parsed.filter(tag => typeof tag !== 'string' || isVisibleAutomationTag(tag)));
		}
	} catch {
		// Not a list of tags: show it as it is.
	}
	return value;
}

/** One fragment of a value. The end of a value is a missing `nextCursor`; `digest` and `bytes` describe the whole value. */
export interface ICloudProjectAutomationValueFragment {
	readonly text?: string;
	readonly encoding?: string;
	readonly digest?: string;
	readonly bytes?: number;
	readonly nextCursor?: string;
}

/** Reads a fragment of a value. Text is taken as it came; a value that is not text is never re-serialised. */
export function parseCloudProjectAutomationValue(value: unknown): ICloudProjectAutomationValueFragment {
	const record = asRecord(value);
	if (!record) {
		return {};
	}
	return {
		text: asString(record.text) ?? asString(record.value),
		encoding: asString(record.encoding),
		digest: asString(record.digest),
		bytes: typeof record.bytes === 'number' ? record.bytes : undefined,
		nextCursor: asCursor(record.nextCursor),
	};
}

const sha256Pattern = /^[0-9a-f]{64}$/u;

/** Lowercase hex SHA-256 over the UTF-8 bytes of `value`. */
export async function sha256Hex(value: string): Promise<string> {
	const hash = await globalThis.crypto.subtle.digest('SHA-256', new TextEncoder().encode(value));
	return Array.from(new Uint8Array(hash), byte => byte.toString(16).padStart(2, '0')).join('');
}

/**
 * Whether the joined value matches what the service said about the whole value: its UTF-8 length and its SHA-256.
 * A statement the service did not make is not checked; one it made that does not match makes the value unreadable.
 */
export async function verifyCloudProjectAutomationValue(joined: string, expected: { readonly bytes?: number; readonly digest?: string }): Promise<boolean> {
	if (expected.bytes !== undefined && new TextEncoder().encode(joined).length !== expected.bytes) {
		return false;
	}
	if (expected.digest !== undefined) {
		return sha256Pattern.test(expected.digest) && await sha256Hex(joined) === expected.digest;
	}
	return true;
}

export function normalizeProposalChange(field: string, before: string | undefined, after: string | undefined, json = false): ICloudProjectAutomationProposalChange | undefined {
	if (field === 'tags') {
		// Without a JSON declaration the tags cannot be told from the service's own bookkeeping tags, so they are not shown.
		if (!json) {
			return { field, before: undefined, after: undefined, json };
		}
		const visibleBefore = stripBookkeepingTags(before);
		const visibleAfter = stripBookkeepingTags(after);
		return visibleBefore === visibleAfter ? undefined : { field, before: visibleBefore, after: visibleAfter, json };
	}
	return { field, before, after, json };
}

/** An item by item comparison of a list value. Items are shown as text, as received. */
export interface ICloudProjectListDiff {
	readonly removed: readonly string[];
	readonly added: readonly string[];
	readonly unchanged: number;
	/** The same items in a different order. */
	readonly reordered: boolean;
}

function canonicalJson(value: unknown): string {
	if (Array.isArray(value)) {
		return `[${value.map(canonicalJson).join(',')}]`;
	}
	if (value && typeof value === 'object') {
		const record = value as Record<string, unknown>;
		return `{${Object.keys(record).sort().map(key => `${JSON.stringify(key)}:${canonicalJson(record[key])}`).join(',')}}`;
	}
	return JSON.stringify(value);
}

function readJsonList(text: string | undefined): unknown[] | undefined {
	if (text === undefined) {
		return undefined;
	}
	if (!text.trim()) {
		return [];
	}
	try {
		const value: unknown = JSON.parse(text);
		return Array.isArray(value) ? value : undefined;
	} catch {
		return undefined;
	}
}

/**
 * Compares two values that are lists, item by item, so that a change to one item is not shown as a change to all.
 * Returns `undefined` when either side is not a list or is unavailable, in which case the values are shown as text.
 */
export function diffCloudProjectListValues(before: string | undefined, after: string | undefined): ICloudProjectListDiff | undefined {
	const left = readJsonList(before);
	const right = readJsonList(after);
	if (!left || !right) {
		return undefined;
	}
	const show = (item: unknown) => typeof item === 'string' ? item : JSON.stringify(item);
	const remaining = new Map<string, number>();
	for (const item of right) {
		const key = canonicalJson(item);
		remaining.set(key, (remaining.get(key) ?? 0) + 1);
	}
	const removed: string[] = [];
	let unchanged = 0;
	for (const item of left) {
		const key = canonicalJson(item);
		const count = remaining.get(key) ?? 0;
		if (count > 0) {
			remaining.set(key, count - 1);
			unchanged++;
		} else {
			removed.push(show(item));
		}
	}
	const added: string[] = [];
	const taken = new Map<string, number>();
	for (const item of right) {
		const key = canonicalJson(item);
		const available = remaining.get(key) ?? 0;
		const used = taken.get(key) ?? 0;
		if (used < available) {
			taken.set(key, used + 1);
			added.push(show(item));
		}
	}
	const reordered = !removed.length && !added.length && left.some((item, index) => canonicalJson(item) !== canonicalJson(right[index]));
	return { removed, added, unchanged, reordered };
}

/** What the service says about a set of triggers before they are saved. */
export interface ICloudProjectTriggerValidation {
	/** When the automation would start next, if the service says. */
	readonly next?: string;
	readonly warnings: readonly string[];
}

/** Which automations belong to a project, as the service decides it. */
export interface ICloudProjectAutomationSelection {
	/** The automations of the project, as `repositoryId/automationId`. Absent when the answer could not be read, so nothing can be told about membership. */
	readonly members: ReadonlySet<string> | undefined;
	/** Whether the service could not read everything, so the list is incomplete. */
	readonly partial: boolean;
	/** The tags a new automation gets: only plain tags of the selectors. Empty when none of them is one. */
	readonly tags: readonly string[];
	/** Whether the selectors include the project's own tag, which is then a valid tag for a new automation. */
	readonly includesProjectTag: boolean;
}

const plainTag = /^[\w.\-/:]+(?:=[\w.\-/:]+)?$/u;

/** Reads the preview of a project's selectors. Selectors can be expressions; only a plain `key`, `key=value` or `project:<id>` term is usable as a tag. */
export function parseCloudProjectAutomationSelection(value: unknown, projectId?: string): ICloudProjectAutomationSelection {
	const record = asRecord(value);
	let members: Set<string> | undefined;
	if (Array.isArray(record?.automations)) {
		members = new Set<string>();
		for (const item of record.automations) {
			const entry = asRecord(item);
			const repositoryId = asRepositoryId(entry?.repositoryId);
			const automationId = asString(entry?.automationId);
			if (repositoryId && automationId) {
				members.add(`${repositoryId}/${automationId}`);
			}
		}
	}
	const selectors = Array.isArray(record?.selectors) && record.selectors.length ? record.selectors : Array.isArray(record?.defaultSelectors) ? record.defaultSelectors : [];
	const expressions = selectors.flatMap(selector => asString(selector) ?? asString(asRecord(selector)?.tag) ?? []).map(selector => selector.trim());
	const tags = expressions.filter(expression => plainTag.test(expression));
	const ownTag = projectId ? `project:${projectId}` : undefined;
	return {
		members,
		partial: record?.partial === true,
		tags,
		includesProjectTag: !!ownTag && expressions.some(expression => expression.split(',').some(term => term.trim() === ownTag)),
	};
}

/** A schedule changed in the form keeps the other fields it was read with; only its expression is replaced. */
export function withCloudProjectScheduleCron(raw: unknown, cron: string): unknown {
	if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
		return undefined;
	}
	// The new expression goes back to the field it was read from, so no stale second value is left.
	const record = raw as Record<string, unknown>;
	const schedule = record.schedule && typeof record.schedule === 'object' && !Array.isArray(record.schedule) ? record.schedule as Record<string, unknown> : undefined;
	if (typeof record.cron === 'string' && record.cron) {
		return { ...record, cron };
	}
	if (typeof record.expression === 'string' && record.expression) {
		return { ...record, expression: cron };
	}
	if (typeof schedule?.cron === 'string' && schedule.cron) {
		return { ...record, schedule: { ...schedule, cron } };
	}
	return { ...record, cron };
}

/** One request to create or change an automation. The ids are kept by the caller so a repeat of the same form is the same request. */
export interface ICloudProjectAutomationSaveRequest {
	readonly commandId: string;
	/** The id of the automation being changed, or a new id when creating. */
	readonly definitionId: string;
	readonly projectId: string;
	readonly input: ICloudProjectAutomationInput;
	/** Present when changing an automation: the version the changes are based on. */
	readonly automation?: ICloudProjectAutomation;
	/** What the form was opened with: only values that differ from it are sent. */
	readonly original?: ICloudProjectAutomationOriginal;
	/** The tags a new automation gets; the project's own tag when empty. */
	readonly tags?: readonly string[];
}

/** The values of an automation as they were read for editing. */
export interface ICloudProjectAutomationOriginal {
	readonly name?: string;
	readonly triggers?: readonly CloudProjectAutomationTrigger[];
	readonly prompt?: string;
	readonly modelId?: string;
	readonly reasoningEffort?: string;
}

/** A model an automation can run with. */
export interface ICloudProjectAutomationModelOption {
	readonly id: string;
	readonly name: string;
	readonly reasoningEfforts: readonly string[];
}

/** Keeps the models the account may use: a policy state that is empty or `enabled`. A missing list is an empty one. */
export function parseCloudProjectAutomationModels(value: unknown): readonly ICloudProjectAutomationModelOption[] {
	const list = Array.isArray(value) ? value : asRecord(value)?.models ?? asRecord(value)?.items;
	if (!Array.isArray(list)) {
		return [];
	}
	return list.flatMap(entry => {
		const record = asRecord(entry);
		const id = asString(record?.id);
		const policyState = record?.policyState;
		if (!record || !id || !(policyState === undefined || policyState === null || policyState === '' || policyState === 'enabled')) {
			return [];
		}
		const efforts = Array.isArray(record.reasoningEfforts) ? record.reasoningEfforts.flatMap(effort => asString(effort) ? [asString(effort)!] : []) : [];
		return [{ id, name: text(record.name, maxName) || id, reasoningEfforts: efforts }];
	});
}

/** One kind of event an automation can start on. */
export interface ICloudProjectTriggerCatalogEntry {
	readonly event: string;
	readonly label: string;
	/** The actions that can be used; empty when the event has none to choose. */
	readonly actions: readonly string[];
	/** The conclusions a completed check can be limited to, by joined event and action; absent when the service gives none. */
	readonly conclusions: ReadonlyMap<string, readonly string[]>;
}

/** Reads the trigger catalog, leaving out events and actions the service does not support. */
export function parseCloudProjectTriggerCatalog(value: unknown): readonly ICloudProjectTriggerCatalogEntry[] {
	const entries = asRecord(value)?.entries;
	if (!Array.isArray(entries)) {
		return [];
	}
	return entries.flatMap(entry => {
		const record = asRecord(entry);
		const event = asString(record?.event);
		if (!record || !event || record.supported === false) {
			return [];
		}
		const unsupported = new Set((Array.isArray(record.unsupportedActions) ? record.unsupportedActions : []).flatMap(item => {
			const action = asString(asRecord(item)?.action) ?? asString(item);
			return action && asRecord(item)?.supported !== true ? [action] : [];
		}));
		const actions = (Array.isArray(record.actions) ? record.actions : []).flatMap(item => {
			const action = asString(item) ?? asString(asRecord(item)?.action);
			return action && !unsupported.has(action) ? [action] : [];
		});
		const conclusionsByEvent = asRecord(asRecord(value)?.conclusions);
		const conclusions = new Map<string, readonly string[]>();
		for (const [key, list] of Object.entries(conclusionsByEvent ?? {})) {
			const values = Array.isArray(list) ? [...new Set(list.flatMap(item => asString(item) ?? []))] : [];
			if (key.split('.')[0] === event && values.length) {
				conclusions.set(key, values);
			}
		}
		return [{ event, label: text(record.label, maxName) || event, actions, conclusions }];
	});
}

/** What an automation used over a period. A figure the service does not give is absent. */
export interface ICloudProjectAutomationUsage {
	readonly runs?: number;
	readonly inputTokens?: number;
	readonly cacheReadTokens?: number;
	readonly outputTokens?: number;
	/** In billionths of a credit. */
	readonly aiCreditsNano?: number;
	/** Whether the figures may be too low: some turns had no stored usage, or the scan did not finish. */
	readonly atLeast: boolean;
	/** Turns without stored usage. */
	readonly notRecordedTurns?: number;
}

function optionalCount(value: unknown): number | undefined {
	return typeof value === 'number' && Number.isFinite(value) && value >= 0 ? value : undefined;
}

export function parseCloudProjectAutomationUsage(value: unknown): ICloudProjectAutomationUsage {
	const record = asRecord(value);
	return {
		runs: optionalCount(record?.runs),
		inputTokens: optionalCount(record?.inputTokens),
		cacheReadTokens: optionalCount(record?.cacheReadTokens),
		outputTokens: optionalCount(record?.outputTokens),
		aiCreditsNano: optionalCount(record?.aiCreditsNano),
		atLeast: record?.lowerBound === true || record?.complete === false,
		notRecordedTurns: optionalCount(asRecord(record?.turns)?.notRecorded),
	};
}

/** One entry of the history of changes to an automation. */
export interface ICloudProjectAutomationRevisionSummary {
	readonly revisionId: string;
	readonly baseRevisionId?: string;
	readonly createdAt?: string;
	/** The fields that changed, without the bookkeeping tags. */
	readonly changedFields: readonly string[];
	/** Whether the service said which fields changed at all. */
	readonly fieldsKnown: boolean;
	/** Whether tags are among the changed fields. */
	readonly tagsChanged: boolean;
}

/** The longest cursor the service issues. A cursor goes back byte for byte, so it is never cut or sanitized. */
const maxCursorLength = 8192;

function asCursor(value: unknown): string | undefined {
	return typeof value === 'string' && value.length > 0 && value.length <= maxCursorLength ? value : undefined;
}

export type CloudProjectRevisionChangeKind = 'created' | 'changed' | 'tagsOnly' | 'unknown';

/** The first revision has no base and lists every field as changed, but a page that is partial may hide the base. */
export function classifyCloudProjectRevision(revision: ICloudProjectAutomationRevisionSummary, pagePartial: boolean): CloudProjectRevisionChangeKind {
	if (!revision.baseRevisionId && !pagePartial) {
		return 'created';
	}
	if (revision.changedFields.length) {
		return 'changed';
	}
	if (revision.fieldsKnown && revision.tagsChanged) {
		return 'tagsOnly';
	}
	return 'unknown';
}

export interface ICloudProjectAutomationRevisionsPage {
	readonly revisions: readonly ICloudProjectAutomationRevisionSummary[];
	readonly nextCursor?: string;
	/** Whether the service could not read all of the history. */
	readonly partial: boolean;
}

export function parseCloudProjectAutomationRevisions(value: unknown): ICloudProjectAutomationRevisionsPage {
	const record = asRecord(value);
	const revisions = (Array.isArray(record?.revisions) ? record.revisions : []).flatMap((item): ICloudProjectAutomationRevisionSummary[] => {
		const entry = asRecord(item);
		const revisionId = text(entry?.revisionId, maxName);
		if (!revisionId) {
			return [];
		}
		const fields = Array.isArray(entry?.changedFields) ? entry.changedFields.filter((field): field is string => typeof field === 'string') : undefined;
		return [{
			revisionId,
			baseRevisionId: text(entry?.baseRevisionId, maxName) || undefined,
			createdAt: text(entry?.createdAt, maxName),
			changedFields: (fields ?? []).flatMap(field => field !== 'tags' ? [sanitizeCloudProjectsText(field, maxName)] : []),
			fieldsKnown: !!fields?.length,
			tagsChanged: !!fields?.includes('tags'),
		}];
	});
	return { revisions, nextCursor: asCursor(record?.nextCursor), partial: record?.partial === true };
}

/** A past version of an automation, in full. */
export interface ICloudProjectAutomationRevision {
	readonly revisionId: string;
	/** Never log this: the prompt of an automation is private. */
	readonly prompt?: string;
	readonly modelId?: string;
	readonly reasoningEffort?: string;
	readonly triggers: readonly CloudProjectAutomationTrigger[];
}

export function parseCloudProjectAutomationRevision(value: unknown, revisionId: string): ICloudProjectAutomationRevision {
	const record = asRecord(asRecord(value)?.revision) ?? asRecord(value);
	return {
		revisionId,
		prompt: text(record?.prompt),
		modelId: text(record?.modelId, maxName) || undefined,
		reasoningEffort: text(record?.reasoningEffort, maxName) || undefined,
		triggers: (Array.isArray(record?.triggers) ? record.triggers : []).flatMap(trigger => parseTrigger(trigger) ?? []),
	};
}

/** One credential of an automation. A secret's value is never readable; only that it is set. */
export interface ICloudProjectAutomationCredential {
	/** As the service sent it; it is sent back unchanged when the credential is removed. */
	readonly name: string;
	/** `oidc` or `secret`; any other value is shown as it is. */
	readonly kind: string;
	readonly audience?: string;
	readonly configured: boolean;
	readonly available: boolean;
	readonly createdAt?: string;
	readonly updatedAt?: string;
}

export interface ICloudProjectAutomationCredentials {
	readonly items: readonly ICloudProjectAutomationCredential[];
	/** The subject an identity token of the automation carries, which a cloud provider is told to trust. */
	readonly oidcSubject?: string;
}

/** What is written for one credential. A secret's value is write-only. */
export type CloudProjectAutomationCredentialInput =
	| { readonly kind: 'oidc'; readonly audience: string }
	| { readonly kind: 'secret'; readonly value: string };

export function parseCloudProjectAutomationCredentials(value: unknown): ICloudProjectAutomationCredentials {
	const record = asRecord(value);
	const items = (Array.isArray(record?.items) ? record.items : []).flatMap((entry): ICloudProjectAutomationCredential[] => {
		const item = asRecord(entry);
		const name = asString(item?.name);
		if (!item || !name) {
			return [];
		}
		return [{
			name,
			kind: asString(item.kind) ?? 'unknown',
			audience: asString(item.audience),
			configured: item.configured === true,
			available: item.available === true,
			createdAt: asString(item.createdAt),
			updatedAt: asString(item.updatedAt),
		}];
	});
	return { items, oidcSubject: asString(asRecord(record?.oidc)?.subject) };
}
