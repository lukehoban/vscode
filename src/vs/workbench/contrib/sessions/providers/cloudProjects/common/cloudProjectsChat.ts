/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { URI } from '../../../../../../base/common/uri.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { ICloudProjectMessage, ICloudProjectSession, parseCloudProjectMessage, parseCloudProjectSession } from './cloudProjects.js';
import { classifyCloudProjectsTool } from './cloudProjectsToolCards.js';

/** The chat session type, and URI scheme, of a project's coordinator conversation. */
export const CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE = 'cloud-projects-coordinator';

/** Names a worker in the chat surface. Not a session type: a worker's conversation uses the coordinator's type and scheme. */
export const CLOUD_PROJECTS_WORKER_AGENT_ID = 'cloud-projects-worker';

export function getCloudProjectsCoordinatorResource(sessionId: string): URI {
	return URI.from({ scheme: CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, path: `/${encodeURIComponent(sessionId)}` });
}

export function parseCloudProjectsCoordinatorResource(resource: URI): string | undefined {
	if (resource.scheme !== CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE) {
		return undefined;
	}
	const raw = resource.path.replace(/^\//u, '');
	if (!raw) {
		return undefined;
	}
	try {
		return decodeURIComponent(raw);
	} catch {
		return undefined;
	}
}

/**
 * The command kinds sent to `POST /sessions/:id/commands`. They follow what the shipping mobile client is
 * known to send; the server contract itself has not been checked, so parsing of replies stays lenient.
 */
export const CloudProjectsCommandKind = {
	Send: 'send',
	/** Answers a question: `{requestId, answer}`. */
	Input: 'input',
	/** Declines a question: `{requestId}`. */
	InputDecline: 'input_decline',
	/** Allows or denies a permission request: `{requestId, approved}`. */
	Permission: 'permission',
	/** Cancels a turn: `{turnId}`. */
	Cancel: 'cancel',
	SetModel: 'model',
} as const;
export type CloudProjectsCommandKind = typeof CloudProjectsCommandKind[keyof typeof CloudProjectsCommandKind];

export interface ICloudProjectPendingInput {
	readonly id: string;
	readonly question: string;
	readonly choices: readonly string[];
	readonly allowFreeform: boolean;
}

export interface ICloudProjectPendingPermission {
	readonly id: string;
	readonly title: string;
	readonly description?: string;
	/** The service's reason the request could not be applied, if it reports one. */
	readonly error?: string;
	/** Whether the description was cut short, so the whole request must be seen before it is allowed. */
	readonly descriptionShortened?: boolean;
}

export interface ICloudProjectModelChoice {
	readonly id: string;
	readonly name: string;
	/** Why the model can't be picked, from the service; a choice with a reason is never offered. */
	readonly unavailableReason?: string;
	readonly selectable?: boolean;
	readonly policyState?: string;
}

export interface ICloudProjectModelSelection {
	readonly current?: { readonly id: string; readonly name: string };
	readonly choices: readonly ICloudProjectModelChoice[];
	readonly unavailableReason?: string;
}

export interface ICloudProjectConfigOption {
	readonly values: readonly string[];
	readonly labels: Readonly<Record<string, string>>;
	readonly default?: string;
}

export interface ICloudProjectModelConfig {
	readonly current: { readonly reasoningEffort?: string; readonly contextTier?: string };
	/** What each group of models supports; a model absent from every group has no extra settings. */
	readonly options: readonly { readonly modelIds: readonly string[]; readonly reasoningEffort?: ICloudProjectConfigOption; readonly contextTier?: ICloudProjectConfigOption }[];
}

export interface ICloudProjectHistoryInfo {
	readonly generation?: string;
	readonly lineage?: string;
	/** The cursor of the next older page, when there is one. */
	readonly before?: string;
	/** The session whose conversation this one continues, when its own history runs out. */
	readonly predecessor?: string;
}

/** What `GET /sessions/:id` returns, without the wake side effects of sending. */
export interface ICloudProjectChatSnapshot {
	readonly session: ICloudProjectSession;
	readonly history: ICloudProjectHistoryInfo;
	readonly pendingInput?: ICloudProjectPendingInput;
	readonly pendingPermission?: ICloudProjectPendingPermission;
	readonly modelSelection?: ICloudProjectModelSelection;
	readonly modelConfig?: ICloudProjectModelConfig;
}

export interface ICloudProjectHistoryPage {
	readonly messages: readonly ICloudProjectMessage[];
	readonly before?: string;
}

function asRecord(value: unknown): Record<string, unknown> | undefined {
	return typeof value === 'object' && value !== null && !Array.isArray(value) ? value as Record<string, unknown> : undefined;
}

function asString(value: unknown): string | undefined {
	return typeof value === 'string' && value ? value : typeof value === 'number' && Number.isFinite(value) ? String(value) : undefined;
}

function parseHistoryInfo(value: unknown): ICloudProjectHistoryInfo {
	const record = asRecord(value);
	const predecessor = record?.predecessor;
	return {
		generation: asString(record?.generation),
		lineage: asString(record?.lineage),
		before: asString(record?.before),
		predecessor: asString(predecessor) ?? asString(asRecord(predecessor)?.sessionId),
	};
}

function parseNamedModel(value: unknown): { id: string; name: string } | undefined {
	const record = asRecord(value);
	const id = asString(record?.id);
	return id ? { id, name: asString(record?.name) ?? id } : undefined;
}

/** Reads the model list tolerantly: a missing or null list is empty, entries without an id are skipped, enums stay open. */
export function parseCloudProjectModelSelection(value: unknown): ICloudProjectModelSelection | undefined {
	const record = asRecord(value);
	if (!record) {
		return undefined;
	}
	const choices: ICloudProjectModelChoice[] = [];
	for (const entry of Array.isArray(record.choices) ? record.choices : []) {
		const model = parseNamedModel(entry);
		if (!model) {
			continue;
		}
		const choice = asRecord(entry);
		choices.push({
			...model,
			unavailableReason: asString(choice?.unavailableReason),
			selectable: typeof choice?.selectable === 'boolean' ? choice.selectable : undefined,
			policyState: asString(asRecord(choice?.policy)?.state),
		});
	}
	return { current: parseNamedModel(record.current), choices, unavailableReason: asString(record.unavailableReason) };
}

/** A choice is pickable when it has no unavailable reason, isn't marked unselectable, and its policy is absent or enabled. */
export function isCloudProjectModelPickable(choice: ICloudProjectModelChoice): boolean {
	return !choice.unavailableReason && choice.selectable !== false && (choice.policyState === undefined || choice.policyState === 'enabled');
}

function parseConfigOption(value: unknown): ICloudProjectConfigOption | undefined {
	const record = asRecord(value);
	if (!record || !Array.isArray(record.values)) {
		return undefined;
	}
	const values = record.values.filter((entry): entry is string => typeof entry === 'string' && !!entry);
	const labels: Record<string, string> = {};
	for (const [key, label] of Object.entries(asRecord(record.labels) ?? {})) {
		if (typeof label === 'string') {
			labels[key] = label;
		}
	}
	return values.length ? { values, labels, default: asString(record.default) } : undefined;
}

export function parseCloudProjectModelConfig(value: unknown): ICloudProjectModelConfig | undefined {
	const record = asRecord(value);
	if (!record) {
		return undefined;
	}
	const current = asRecord(record.current);
	return {
		current: { reasoningEffort: asString(current?.reasoningEffort), contextTier: asString(current?.contextTier) },
		options: (Array.isArray(record.options) ? record.options : []).flatMap(entry => {
			const option = asRecord(entry);
			const modelIds = Array.isArray(option?.modelIds) ? option.modelIds.filter((id): id is string => typeof id === 'string') : [];
			return option && modelIds.length ? [{ modelIds, reasoningEffort: parseConfigOption(option.reasoningEffort), contextTier: parseConfigOption(option.contextTier) }] : [];
		}),
	};
}

/** The body of a `model` command. `autoTier` is only meaningful for the automatic model, so it is dropped for any other. */
export function createCloudProjectsModelPayload(modelId: string, settings: { readonly reasoningEffort?: string; readonly autoTier?: string } = {}): Record<string, string> {
	return {
		modelId,
		...(settings.reasoningEffort ? { reasoningEffort: settings.reasoningEffort } : {}),
		...(modelId === 'auto' && settings.autoTier ? { autoTier: settings.autoTier } : {}),
	};
}

export function parseCloudProjectChatSnapshot(value: unknown): ICloudProjectChatSnapshot | undefined {
	const record = asRecord(value);
	const session = parseCloudProjectSession(value);
	if (!record || !session) {
		return undefined;
	}
	const input = asRecord(record.pendingInput);
	const inputId = asString(input?.id);
	const permission = asRecord(record.pendingPermission);
	const permissionId = asString(permission?.id);
	return {
		session,
		history: parseHistoryInfo(record.history),
		pendingInput: input && inputId ? {
			id: inputId,
			question: typeof input.question === 'string' ? input.question : '',
			choices: Array.isArray(input.choices) ? input.choices.filter((choice): choice is string => typeof choice === 'string') : [],
			allowFreeform: input.allowFreeform !== false,
		} : undefined,
		pendingPermission: permission && permissionId ? {
			id: permissionId,
			title: typeof permission.title === 'string' ? permission.title : '',
			description: typeof permission.description === 'string' ? permission.description : undefined,
			error: typeof permission.error === 'string' ? permission.error : undefined,
			descriptionShortened: permission.descriptionShortened === true || permission.truncated === true || permission.descriptionTruncated === true || !!asRecord(permission.description)?.cursor,
		} : undefined,
		modelSelection: parseCloudProjectModelSelection(record.modelSelection),
		modelConfig: parseCloudProjectModelConfig(record.modelConfig),
	};
}

export function parseCloudProjectHistoryPage(value: unknown): ICloudProjectHistoryPage | undefined {
	const record = asRecord(value);
	if (!record || !Array.isArray(record.messages)) {
		return undefined;
	}
	return {
		messages: record.messages.map(parseCloudProjectMessage).filter((message): message is ICloudProjectMessage => !!message),
		before: asString(record.before) ?? asString(asRecord(record.history)?.before) ?? asString(record.nextCursor),
	};
}

/**
 * Merges an older page in front of the messages already known. A message seen
 * again keeps its newer content, so a page that overlaps a live message cannot
 * duplicate or roll it back.
 */
export function mergeCloudProjectMessages(older: readonly ICloudProjectMessage[], newer: readonly ICloudProjectMessage[]): readonly ICloudProjectMessage[] {
	const newerIds = new Set(newer.map(message => message.id));
	const seen = new Set<string>();
	const result: ICloudProjectMessage[] = [];
	for (const message of older) {
		if (!newerIds.has(message.id) && !seen.has(message.id)) {
			seen.add(message.id);
			result.push(message);
		}
	}
	for (const message of newer) {
		if (!seen.has(message.id)) {
			seen.add(message.id);
			result.push(message);
		}
	}
	return result;
}

/** Whether a changed generation or lineage means the transcript read so far no longer belongs to the session. */
export function didCloudProjectHistoryReset(previous: ICloudProjectHistoryInfo | undefined, next: ICloudProjectHistoryInfo): boolean {
	if (!previous) {
		return false;
	}
	const lineageChanged = previous.lineage !== undefined && next.lineage !== undefined && previous.lineage !== next.lineage;
	const generationChanged = previous.generation !== undefined && next.generation !== undefined && previous.generation !== next.generation;
	// A new generation of the same lineage still continues the older messages already loaded.
	const sameLineage = previous.lineage !== undefined && previous.lineage === next.lineage;
	return lineageChanged || generationChanged && !sameLineage;
}

export type CloudProjectsChatState =
	| { readonly kind: 'signedOut' }
	| { readonly kind: 'unavailable' }
	| { readonly kind: 'projectStopped' }
	| { readonly kind: 'archived' }
	| { readonly kind: 'closed'; readonly reason: 'ended' | 'repositoriesChanged' | 'readOnly' }
	| { readonly kind: 'notStarted' }
	| { readonly kind: 'connecting' }
	| { readonly kind: 'held'; readonly resetAt?: string }
	| { readonly kind: 'failed'; readonly error?: string }
	| { readonly kind: 'waitingForAnswer'; readonly input: ICloudProjectPendingInput }
	| { readonly kind: 'waitingForPermission'; readonly permission: ICloudProjectPendingPermission }
	| { readonly kind: 'working' }
	| { readonly kind: 'ready' };

export interface ICloudProjectsChatStateInput {
	/** The coordinator's session id on its project, or `undefined` while none was started. */
	readonly coordinatorSessionId?: string;
	/** `coordinator.hold.resetAt`, present while the coordinator is held until a GitHub limit resets. */
	readonly hold?: { readonly resetAt?: string };
	readonly projectStopped?: boolean;
	readonly snapshot?: ICloudProjectChatSnapshot;
	readonly loadError?: unknown;
}

const connectingStatuses = new Set(['provisioning', 'connecting', 'reconnecting']);
const modelChangeStatuses = new Set(['ready', 'idle', 'running']);

/** Model changes are only accepted while the session is ready, idle or running; an unreported status isn't held back. */
export function canChangeCloudProjectsModel(status: string | undefined): boolean {
	return !status || modelChangeStatuses.has(status.toLowerCase());
}

/** Derives the one state the chat presents from what the service last reported. */
export function deriveCloudProjectsChatState(input: ICloudProjectsChatStateInput): CloudProjectsChatState {
	if (input.loadError) {
		const error = input.loadError;
		if (error instanceof CloudProjectsApiError) {
			if (error.code === 'not_signed_in') {
				return { kind: 'signedOut' };
			}
			if (error.code === 'not_authorized' || error.status === 404 || error.status === 410) {
				return { kind: 'unavailable' };
			}
		}
		if (!input.snapshot) {
			return { kind: 'unavailable' };
		}
	}
	if (input.projectStopped) {
		return { kind: 'projectStopped' };
	}
	if (!input.snapshot) {
		if (input.hold) {
			return { kind: 'held', resetAt: input.hold.resetAt };
		}
		return { kind: 'notStarted' };
	}
	const { session, pendingInput, pendingPermission } = input.snapshot;
	const status = session.status?.toLowerCase();
	if (status === 'archived') {
		return { kind: 'archived' };
	}
	// A shared conversation that can't take messages says why, so it isn't mistaken for an archived one.
	if (status === 'closed_ended' || status === 'closed_repositories_changed' || status === 'read_only') {
		return { kind: 'closed', reason: status === 'closed_ended' ? 'ended' : status === 'read_only' ? 'readOnly' : 'repositoriesChanged' };
	}
	if ((status === 'not_started' || status === 'created') && session.messages.length === 0) {
		return { kind: 'notStarted' };
	}
	if (status === 'stopped') {
		return { kind: 'projectStopped' };
	}
	if (status && connectingStatuses.has(status)) {
		return { kind: 'connecting' };
	}
	if (status === 'failed' || status === 'error') {
		return { kind: 'failed', error: session.error };
	}
	if (input.hold) {
		return { kind: 'held', resetAt: input.hold.resetAt };
	}
	if (pendingPermission) {
		return { kind: 'waitingForPermission', permission: pendingPermission };
	}
	if (pendingInput) {
		return { kind: 'waitingForAnswer', input: pendingInput };
	}
	if (session.activeTurnId || status === 'working' || status === 'running' || status === 'starting') {
		return { kind: 'working' };
	}
	return { kind: 'ready' };
}

/** Whether the user may send into this state: archived and stopped chats must be restored first, held and failed chats recovered. */
export function canSendInCloudProjectsChatState(state: CloudProjectsChatState): boolean {
	switch (state.kind) {
		case 'ready':
		case 'working':
		case 'notStarted':
		case 'waitingForAnswer':
		case 'waitingForPermission':
			return true;
		default:
			return false;
	}
}

export interface ICloudProjectRecovery {
	readonly canReconnect: boolean;
	readonly canStartFresh: boolean;
	readonly canReplace: boolean;
}

export function parseCloudProjectRecovery(value: unknown): ICloudProjectRecovery {
	const record = asRecord(value);
	const options = asRecord(record?.options) ?? record;
	return {
		// Reconnecting keeps the sandbox, so it is on offer unless the service says otherwise.
		canReconnect: options?.canReconnect !== false,
		canStartFresh: options?.canStartFresh === true,
		canReplace: options?.canReplace === true,
	};
}

/** What a failed write means for the user, so one place decides what is said and whether a retry is safe. */
export type CloudProjectsSendFailure =
	| { readonly kind: 'unknownOutcome' }
	| { readonly kind: 'turnActive' }
	| { readonly kind: 'sessionNotReady' }
	| { readonly kind: 'modelUnavailable' }
	| { readonly kind: 'modelConfigUnavailable' }
	| { readonly kind: 'archived' }
	| { readonly kind: 'sessionStopped' }
	| { readonly kind: 'notAuthorized' }
	| { readonly kind: 'signedOut' }
	| { readonly kind: 'rejected'; readonly code: string; readonly message: string };

/**
 * Whether a send that ended in an error puts its text and images back in the input. Only a refusal that
 * definitely did not reach the service does; once the command was accepted, restoring it would invite a duplicate.
 */
export function shouldRestoreCloudProjectsDraft(hasError: boolean, mayHaveBeenSent: boolean, answeredConfirmation: boolean): boolean {
	return hasError && !mayHaveBeenSent && !answeredConfirmation;
}

/** Whether a failed send may still have reached the service: an unknown outcome, or a session that wasn't ready (the outbox sends that again). Only a definite refusal can be taken back into the input. */
export function mayCloudProjectsSendHaveBeenDelivered(failure: CloudProjectsSendFailure): boolean {
	return failure.kind === 'unknownOutcome' || failure.kind === 'sessionNotReady';
}

const authCodes = new Set(['auth_required', 'authorization_required', 'credential_expired', 'sso_required', 'organization_sso_required']);

export function classifyCloudProjectsSendFailure(error: unknown): CloudProjectsSendFailure {
	if (error instanceof CloudProjectsApiError) {
		if (error.code === 'not_signed_in') {
			return { kind: 'signedOut' };
		}
		if (error.code === 'not_authorized') {
			return { kind: 'notAuthorized' };
		}
		if (authCodes.has(error.code)) {
			return { kind: 'signedOut' };
		}
		switch (error.code) {
			case 'turn_active': return { kind: 'turnActive' };
			case 'session_not_ready': return { kind: 'sessionNotReady' };
			case 'model_unavailable': return { kind: 'modelUnavailable' };
			case 'model_config_unavailable': return { kind: 'modelConfigUnavailable' };
			case 'session_archived': return { kind: 'archived' };
			case 'session_stopped': return { kind: 'sessionStopped' };
		}
		if (error.outcomeUnknown || error.code === 'unknown_outcome') {
			return { kind: 'unknownOutcome' };
		}
		return { kind: 'rejected', code: error.code, message: error.message };
	}
	if (error instanceof TypeError) {
		return { kind: 'unknownOutcome' };
	}
	return { kind: 'rejected', code: 'unknown', message: error instanceof Error ? error.message : String(error) };
}

/** The longest message text the service takes, in UTF-8 bytes. */
export const CLOUD_PROJECTS_MAX_MESSAGE_BYTES = 64 * 1024;

export function isCloudProjectsMessageTooLong(text: string): boolean {
	return new TextEncoder().encode(text).byteLength > CLOUD_PROJECTS_MAX_MESSAGE_BYTES;
}

/** Images a message may carry: at most four, five MiB in total. */
export const CLOUD_PROJECTS_MAX_ATTACHMENTS = 4;
export const CLOUD_PROJECTS_MAX_ATTACHMENT_BYTES = 5 * 1024 * 1024;

export function validateCloudProjectsAttachments(sizes: readonly number[]): 'tooMany' | 'tooLarge' | undefined {
	if (sizes.length > CLOUD_PROJECTS_MAX_ATTACHMENTS) {
		return 'tooMany';
	}
	return sizes.reduce((total, size) => total + size, 0) > CLOUD_PROJECTS_MAX_ATTACHMENT_BYTES ? 'tooLarge' : undefined;
}

const markdownImagePattern = /!\[(?<alt>[^\]\n]*)\]\((?<url>[^)\s]+)(?:\s+"[^"\n]*")?\)/gu;

const trustedImageHosts = ['github.com', 'githubusercontent.com', 'githubassets.com'];

/** Images load automatically only from GitHub's own hosts and their subdomains. */
export function isTrustedCloudProjectsImageHost(hostname: string): boolean {
	const host = hostname.toLowerCase();
	return trustedImageHosts.some(trusted => host === trusted || host.endsWith(`.${trusted}`));
}

/**
 * Replaces image references in agent-authored markdown with a plain-text card
 * naming the alt text and host, so rendering never fetches an arbitrary URL. Images on GitHub's own hosts are kept.
 */
export function neutralizeExternalCloudProjectImages(markdown: string, describeWithHost: (alt: string, host: string) => string, describeWithoutHost: (alt: string) => string): string {
	return markdown.replace(markdownImagePattern, (match, ...args: unknown[]) => {
		const groups = args[args.length - 1] as { alt: string; url: string };
		const alt = groups.alt.replace(/[[\]\\`*_<>]/gu, '').trim();
		let host: string | undefined;
		try {
			const url = new URL(groups.url);
			host = url.host || undefined;
			if (url.protocol === 'https:' && isTrustedCloudProjectsImageHost(url.hostname)) {
				return match;
			}
		} catch {
			host = undefined;
		}
		return host ? describeWithHost(alt, host) : describeWithoutHost(alt);
	});
}

export type CloudProjectsChatTurnPart =
	| { readonly kind: 'text'; readonly messageId: string; readonly text: string; readonly streaming: boolean }
	| { readonly kind: 'tool'; readonly messageId: string; readonly tool: ICloudProjectMessage['tools'][number] }
	| { readonly kind: 'image'; readonly messageId: string; readonly image: ICloudProjectMessage['images'][number] };

export interface ICloudProjectsChatTurn {
	readonly id: string;
	readonly request?: { readonly messageId: string; readonly text: string; readonly images: ICloudProjectMessage['images']; readonly timestamp?: number };
	readonly response: readonly CloudProjectsChatTurnPart[];
	readonly responseComplete: boolean;
	readonly timestamp?: number;
}

function messageParts(message: ICloudProjectMessage): CloudProjectsChatTurnPart[] {
	const streaming = message.streaming === true;
	const parts: CloudProjectsChatTurnPart[] = [];
	const usedTools = new Set<string>();
	let hasTextPart = false;
	for (const part of message.parts) {
		if (part.kind === 'text' && part.text) {
			hasTextPart = true;
			parts.push({ kind: 'text', messageId: message.id, text: part.text, streaming });
		} else if (part.kind === 'tool' && part.toolId) {
			const tool = message.tools.find(candidate => candidate.id === part.toolId);
			if (tool && !usedTools.has(tool.id)) {
				usedTools.add(tool.id);
				parts.push({ kind: 'tool', messageId: message.id, tool });
			}
		}
	}
	if (!hasTextPart && message.text) {
		parts.unshift({ kind: 'text', messageId: message.id, text: message.text, streaming });
	}
	for (const tool of message.tools) {
		if (!usedTools.has(tool.id)) {
			parts.push({ kind: 'tool', messageId: message.id, tool });
		}
	}
	for (const image of message.images) {
		parts.push({ kind: 'image', messageId: message.id, image });
	}
	return parts;
}

function parseTimestamp(value: string | undefined): number | undefined {
	const time = value ? Date.parse(value) : NaN;
	return Number.isFinite(time) ? time : undefined;
}

/** Leaves out text with nothing to read, which would still take up space, unless it separates two texts. */
function withoutBlankText(parts: readonly CloudProjectsChatTurnPart[]): CloudProjectsChatTurnPart[] {
	const result: CloudProjectsChatTurnPart[] = [];
	parts.forEach((part, index) => {
		const isSeparator = result[result.length - 1]?.kind === 'text' && parts[index + 1]?.kind === 'text';
		if (part.kind !== 'text' || part.text.trim() || isSeparator) {
			result.push(part);
		}
	});
	return result;
}

/**
 * Groups the transcript into turns: each user message opens a turn and the
 * coordinator's messages that follow, until the next user message, are its
 * response. Quiet messages are bookkeeping and stay out of the transcript.
 * Turns opened by them that hold only tool rows join the next such turn, so a
 * run of hidden messages shows as one set of steps and not one reply each.
 */
export function groupCloudProjectMessagesIntoTurns(messages: readonly ICloudProjectMessage[], hasActiveTurn: boolean): readonly ICloudProjectsChatTurn[] {
	const turns: { id: string; request?: ICloudProjectsChatTurn['request']; response: CloudProjectsChatTurnPart[]; timestamp?: number; streaming: boolean }[] = [];
	for (const message of messages) {
		const timestamp = parseTimestamp(message.createdAt);
		if (message.quiet) {
			// A hidden message from the user's side still starts a turn: what follows it is not a reply to the turn before.
			if (message.role === 'user') {
				turns.push({ id: message.id, response: [], timestamp, streaming: false });
			}
			continue;
		}
		if (message.role === 'user') {
			turns.push({
				id: message.id,
				request: { messageId: message.id, text: message.text, images: message.images, timestamp },
				response: [],
				timestamp,
				streaming: false,
			});
			continue;
		}
		let turn = turns[turns.length - 1];
		if (!turn) {
			turn = { id: message.id, response: [], timestamp, streaming: false };
			turns.push(turn);
		}
		for (const part of messageParts(message)) {
			// Memory reads are bookkeeping, and a memory update is told once per turn.
			const card = part.kind === 'tool' ? classifyCloudProjectsTool(part.tool).kind : undefined;
			if (card === 'hidden' || card === 'memoryUpdated' && turn.response.some(existing => existing.kind === 'tool' && classifyCloudProjectsTool(existing.tool).kind === 'memoryUpdated')) {
				continue;
			}
			turn.response.push(part);
		}
		turn.streaming ||= message.streaming === true;
	}
	const joined: typeof turns = [];
	for (const next of turns) {
		const turn = { ...next, response: withoutBlankText(next.response) };
		const previous = joined[joined.length - 1];
		if (previous && !previous.request && !turn.request && previous.response.every(part => part.kind === 'tool' && classifyCloudProjectsTool(part.tool).kind === 'ordinary')) {
			if (turn.response.length || turn.streaming) {
				joined[joined.length - 1] = previous.response.length ? { ...turn, id: previous.id, response: [...previous.response, ...turn.response], streaming: previous.streaming || turn.streaming } : turn;
			}
			continue;
		}
		joined.push(turn);
	}
	return joined.map((turn, index) => ({
		id: turn.id,
		request: turn.request,
		response: turn.response,
		responseComplete: !(turn.streaming || hasActiveTurn && index === joined.length - 1),
		timestamp: turn.timestamp,
	}));
}

/** The text a poll appends to what was already shown of a streaming message, or all of it when the text was rewritten. */
export function getCloudProjectsStreamedDelta(shown: string, current: string): { readonly delta: string; readonly rewritten: boolean } {
	if (current.startsWith(shown)) {
		return { delta: current.slice(shown.length), rewritten: false };
	}
	return { delta: current, rewritten: true };
}
