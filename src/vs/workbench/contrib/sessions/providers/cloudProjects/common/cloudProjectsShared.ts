/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { hasKey } from '../../../../../../base/common/types.js';
import { URI } from '../../../../../../base/common/uri.js';
import { localize } from '../../../../../../nls.js';
import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { ICloudProject, ICloudProjectMessage } from './cloudProjects.js';
import { ICloudProjectChatSnapshot, ICloudProjectHistoryPage, ICloudProjectRecovery, CloudProjectsCommandKind } from './cloudProjectsChat.js';
import { CloudProjectsRecoveryAction, ICloudProjectsChatBackend, ICloudProjectsCommand, ICloudProjectsCommandReceipt, ICloudProjectsEnsureReady } from './cloudProjectsChatApi.js';

/** The chat session type, and URI scheme, of a conversation in a project shared with the user. */
export const CLOUD_PROJECTS_SHARED_SESSION_TYPE = 'cloud-projects-shared';

/** A message may carry between one and this many UTF-8 bytes. */
export const CLOUD_PROJECTS_SHARED_MAX_MESSAGE_BYTES = 2000;

/** How often the shared conversation is read while it works, while it is idle, and how often the project is read. */
export const CLOUD_PROJECTS_SHARED_BUSY_POLL_MS = 3000;
export const CLOUD_PROJECTS_SHARED_IDLE_POLL_MS = 5000;
export const CLOUD_PROJECTS_SHARED_METADATA_POLL_MS = 10000;

export function getCloudProjectsSharedResource(projectId: string): URI {
	return URI.from({ scheme: CLOUD_PROJECTS_SHARED_SESSION_TYPE, path: `/${encodeURIComponent(projectId)}` });
}

export function parseCloudProjectsSharedResource(resource: URI): string | undefined {
	if (resource.scheme !== CLOUD_PROJECTS_SHARED_SESSION_TYPE) {
		return undefined;
	}
	const raw = resource.path.replace(/^\//u, '');
	try {
		return raw ? decodeURIComponent(raw) : undefined;
	} catch {
		return undefined;
	}
}

/** Exactly one of these selects which events are read. */
export type CloudProjectsSharedEventsQuery =
	| { readonly after: string }
	| { readonly before: string }
	| { readonly latest: true };

/** What one read of the events returns. */
export interface ICloudProjectsSharedEvents {
	/** The messages among the events, oldest first. */
	readonly messages: readonly ICloudProjectMessage[];
	/** Where the next read for newer events starts. */
	readonly cursor: string | undefined;
	/** Whether more newer events can be read from the cursor right away. */
	readonly more: boolean;
	/** Where a read for older events starts, when there are older events. */
	readonly olderCursor: string | undefined;
	/** Whether a turn is running at the end of these events, or `undefined` when they say nothing about it. */
	readonly busy: boolean | undefined;
}

/** What the conversation of a shared project reports about itself. */
export interface ICloudProjectsSharedChatMetadata {
	/** `starting`, `active`, `uncertain`, `failed`, `ended`, or another value; `undefined` while no session was started. */
	readonly status?: string;
	/** Whether the person may send a message. */
	readonly canMessage: boolean;
	/** Why the conversation closed: `ended`, `repositories_changed` or another value. */
	readonly closed?: string;
	readonly failure?: string;
}

/** The part of the shared-projects service this feature talks to. */
export interface ICloudProjectsSharedClient {
	getProject(projectId: string): Promise<ICloudProject | undefined>;
	getChat(projectId: string): Promise<ICloudProjectsSharedChatMetadata>;
	getEvents(projectId: string, query: CloudProjectsSharedEventsQuery): Promise<ICloudProjectsSharedEvents>;
	/** Resolves when the service stored the message; throws an unknown-outcome error when it could not say, and a refusal when it was not delivered. */
	sendMessage(projectId: string, commandId: string, content: string): Promise<void>;
	abort(projectId: string, commandId: string): Promise<void>;
}

function asRecord(value: unknown): Record<string, unknown> | undefined {
	return typeof value === 'object' && value !== null && !Array.isArray(value) ? value as Record<string, unknown> : undefined;
}

function asString(value: unknown): string | undefined {
	return typeof value === 'string' && value ? value : undefined;
}

function asId(value: unknown): string | undefined {
	return asString(value) ?? (typeof value === 'number' && Number.isSafeInteger(value) ? String(value) : undefined);
}

/** The wire spellings of the shared service live in this file's parsers, so a change to them stays local. */
const turnStartKinds = new Set(['turn_started']);
const turnEndKinds = new Set(['turn_ended', 'idle', 'error', 'aborted']);

function senderName(value: unknown): string | undefined {
	const record = asRecord(value);
	return asString(value) ?? asString(record?.login) ?? asString(record?.name) ?? asString(record?.id);
}

/** Turns one event into a chat message, or `undefined` for events that are not messages. */
function parseSharedEventMessage(record: Record<string, unknown>): ICloudProjectMessage | undefined {
	const id = asId(record.id);
	const kind = asString(record.kind)?.toLowerCase();
	const text = typeof record.text === 'string' ? record.text : undefined;
	if (!id || text === undefined || (kind !== 'user_message' && kind !== 'assistant_message')) {
		return undefined;
	}
	const sender = kind === 'user_message' ? senderName(record.sender) : undefined;
	return {
		id,
		role: kind === 'user_message' ? 'user' : 'assistant',
		text: sender ? `${sender}: ${text}` : text,
		turnId: asString(record.turnId),
		source: 'person',
		createdAt: asString(record.at),
		tools: [],
		parts: [],
		images: [],
	};
}

export function getCloudProjectsSharedQueryString(query: CloudProjectsSharedEventsQuery): string {
	if (hasKey(query, { after: true })) {
		return `after=${encodeURIComponent(query.after)}`;
	}
	if (hasKey(query, { before: true })) {
		return `before=${encodeURIComponent(query.before)}`;
	}
	return 'latest=true';
}

/**
 * Reads an events response tolerantly: null lists are empty, unreadable events are skipped and unknown
 * kinds and fields are ignored. Whether a turn is running comes from the order of the turn events.
 */
export function parseCloudProjectsSharedEvents(value: unknown): ICloudProjectsSharedEvents {
	const record = asRecord(value);
	const messages: ICloudProjectMessage[] = [];
	let busy: boolean | undefined;
	for (const entry of Array.isArray(record?.events) ? record.events : []) {
		const event = asRecord(entry);
		if (!event) {
			continue;
		}
		const kind = asString(event.kind)?.toLowerCase();
		if (kind && turnStartKinds.has(kind)) {
			busy = true;
		} else if (kind && turnEndKinds.has(kind)) {
			busy = false;
		}
		const message = parseSharedEventMessage(event);
		if (message) {
			messages.push(message);
		}
	}
	return {
		messages,
		cursor: asString(record?.cursor),
		more: record?.more === true,
		olderCursor: record?.earlier === true ? asString(record.earliest) : undefined,
		busy,
	};
}

export function parseCloudProjectsSharedChatMetadata(value: unknown): ICloudProjectsSharedChatMetadata {
	const record = asRecord(value);
	const session = asRecord(record?.session);
	const failure = session?.failure;
	return {
		status: asString(session?.status)?.toLowerCase(),
		canMessage: record?.canMessage === true,
		closed: asString(record?.closed),
		failure: asString(failure) ?? asString(asRecord(failure)?.message),
	};
}

function getHttpsLink(value: string | undefined): string | undefined {
	try {
		return value && new URL(value).protocol === 'https:' ? value : undefined;
	} catch {
		return undefined;
	}
}

/** Reads a shared project, which names its identifier `id` and has an owner. */
export function parseCloudProjectsSharedProject(value: unknown): ICloudProject | undefined {
	const record = asRecord(value);
	const projectId = asId(record?.id);
	const name = asString(record?.name);
	if (!projectId || !name) {
		return undefined;
	}
	const appearance = asRecord(record?.appearance);
	const createdAt = asString(record?.createdAt) ?? '';
	return {
		projectId,
		name,
		createdAt,
		updatedAt: createdAt,
		icon: asString(appearance?.icon),
		color: asString(appearance?.color),
		link: getHttpsLink(asString(record?.link) ?? asString(record?.url)),
		repositories: {
			mode: 'selected',
			repositories: (Array.isArray(record?.repositories) ? record.repositories : []).flatMap(entry => {
				const repository = asRecord(entry);
				const repositoryId = asId(repository?.id);
				const fullName = asString(repository?.fullName);
				return repositoryId && fullName ? [{ repositoryId, fullName }] : [];
			}),
		},
		coordinator: null,
	};
}

/** Reads `{projects, truncated?, nextCursor?}`; a null list is empty. */
export function parseCloudProjectsSharedProjectList(value: unknown): readonly ICloudProject[] {
	const list = asRecord(value)?.projects;
	return (Array.isArray(list) ? list : []).flatMap(entry => {
		const project = parseCloudProjectsSharedProject(entry);
		return project ? [project] : [];
	});
}

function sharedPath(projectId: string, suffix = ''): string {
	return `multiplayer/projects/${encodeURIComponent(projectId)}${suffix}`;
}

/** Reads and writes shared project conversations over the HTTP service. */
export class CloudProjectsSharedClient implements ICloudProjectsSharedClient {

	constructor(private readonly api: CloudProjectsApiClient) { }

	async getProject(projectId: string): Promise<ICloudProject | undefined> {
		const body = await this.api.get<unknown>(sharedPath(projectId));
		return parseCloudProjectsSharedProject(body);
	}

	async getChat(projectId: string): Promise<ICloudProjectsSharedChatMetadata> {
		return parseCloudProjectsSharedChatMetadata(await this.api.get<unknown>(sharedPath(projectId, '/chat')));
	}

	async getEvents(projectId: string, query: CloudProjectsSharedEventsQuery): Promise<ICloudProjectsSharedEvents> {
		return parseCloudProjectsSharedEvents(await this.api.get<unknown>(`${sharedPath(projectId, '/chat/events')}?${getCloudProjectsSharedQueryString(query)}`));
	}

	async sendMessage(projectId: string, commandId: string, content: string): Promise<void> {
		const body = asRecord(await this.api.write<unknown>(sharedPath(projectId, '/chat/messages'), { commandId, content }));
		// The answer names its outcome `state`. An uncertain one is never sent again as a new message.
		const state = asString(body?.state)?.toLowerCase();
		if (state === 'uncertain') {
			throw createUncertainError();
		}
		if (state === 'undelivered') {
			throw new CloudProjectsApiError(localize('cloudProjects.shared.undelivered', "The message was not delivered ({0}).", asString(body?.code) ?? 'undelivered'), asString(body?.code) ?? 'undelivered', undefined, false);
		}
	}

	async abort(projectId: string, commandId: string): Promise<void> {
		try {
			await this.api.write(sharedPath(projectId, '/chat/abort'), { commandId });
		} catch (error) {
			// Nothing was running, so the turn has already stopped.
			if (!(error instanceof CloudProjectsApiError && error.code === 'no_active_turn')) {
				throw error;
			}
		}
	}
}

function createUncertainError(): CloudProjectsApiError {
	return new CloudProjectsApiError(localize('cloudProjects.shared.uncertain', "It is not known whether the message was sent."), 'unknown_outcome', 202, true);
}

/** An in-memory shared service whose conversation answers every message. */
export class CloudProjectsMockSharedClient implements ICloudProjectsSharedClient {

	private readonly _messages: ICloudProjectMessage[] = [];
	private readonly _handled = new Set<string>();
	/** Set by tests to make the next send report an uncertain outcome after storing the message. */
	uncertainNextSend = false;

	constructor(private readonly _projects: readonly ICloudProject[] = []) { }

	async getProject(projectId: string): Promise<ICloudProject | undefined> {
		return this._projects.find(project => project.projectId === projectId);
	}

	async getChat(): Promise<ICloudProjectsSharedChatMetadata> {
		return { canMessage: true };
	}

	async getEvents(_projectId: string, query: CloudProjectsSharedEventsQuery): Promise<ICloudProjectsSharedEvents> {
		const start = hasKey(query, { after: true }) ? Number(query.after) || 0 : 0;
		return { messages: this._messages.slice(start), cursor: String(this._messages.length), more: false, olderCursor: undefined, busy: false };
	}

	async sendMessage(_projectId: string, commandId: string, content: string): Promise<void> {
		if (!this._handled.has(commandId)) {
			this._handled.add(commandId);
			this._messages.push({ id: `m${this._messages.length}`, role: 'user', text: content, tools: [], parts: [], images: [] });
			this._messages.push({ id: `m${this._messages.length}`, role: 'assistant', text: localize('cloudProjects.shared.mockReply', "This is a sample reply."), tools: [], parts: [], images: [] });
		}
		if (this.uncertainNextSend) {
			this.uncertainNextSend = false;
			throw createUncertainError();
		}
	}

	async abort(): Promise<void> { }
}

/** Whether a message fits the service's limit, which counts UTF-8 bytes. */
export function validateCloudProjectsSharedMessage(content: string): 'empty' | 'tooLong' | undefined {
	if (!content.trim()) {
		return 'empty';
	}
	return new TextEncoder().encode(content).length > CLOUD_PROJECTS_SHARED_MAX_MESSAGE_BYTES ? 'tooLong' : undefined;
}

/**
 * Presents a shared project's conversation through the chat backend the coordinator conversation uses,
 * so one chat session type renders both. Events are read incrementally from a cursor; a read that
 * cannot continue from the cursor starts over from the latest events.
 */
const maxEventReads = 10;

/** Only an error that says the cursor itself is unusable starts the transcript over; the other refusals leave it alone. */
function isStaleCursorError(error: unknown): boolean {
	return error instanceof CloudProjectsApiError && (error.status === 410 || error.status === 400 && !error.code || error.code === 'cursor_expired' || error.code === 'invalid_cursor');
}

/** Maps what the conversation reports to the status the chat derives its state from. */
function getSharedStatus(metadata: ICloudProjectsSharedChatMetadata, busy: boolean): string | undefined {
	if (metadata.closed === 'repositories_changed') {
		return 'closed_repositories_changed';
	}
	if (metadata.closed || metadata.status === 'ended') {
		return 'closed_ended';
	}
	if (!metadata.canMessage) {
		return 'read_only';
	}
	if (metadata.status === 'failed') {
		return 'failed';
	}
	if (metadata.status === undefined) {
		return 'not_started';
	}
	// `active` only says the session is live; whether it is working comes from the events.
	return busy || metadata.status === 'starting' ? 'working' : 'idle';
}

export class CloudProjectsSharedChatBackend implements ICloudProjectsChatBackend {

	private readonly _state = new Map<string, { messages: ICloudProjectMessage[]; cursor: string | undefined; olderCursor: string | undefined; busy: boolean }>();

	private readonly _metadata = new Map<string, { readonly readAt: number; readonly value: ICloudProjectsSharedChatMetadata }>();

	constructor(private readonly _client: ICloudProjectsSharedClient, private readonly _now: () => number = () => Date.now()) { }

	/** The conversation's metadata changes slowly, so events are read often and the metadata only every `CLOUD_PROJECTS_SHARED_METADATA_POLL_MS`. */
	private async _getMetadata(projectId: string): Promise<ICloudProjectsSharedChatMetadata> {
		const cached = this._metadata.get(projectId);
		if (cached && this._now() - cached.readAt < CLOUD_PROJECTS_SHARED_METADATA_POLL_MS) {
			return cached.value;
		}
		const readAt = this._now();
		const value = await this._client.getChat(projectId);
		this._metadata.set(projectId, { readAt, value });
		return value;
	}

	async getSnapshot(projectId: string): Promise<ICloudProjectChatSnapshot | undefined> {
		const [metadata] = await Promise.all([this._getMetadata(projectId), this._readEvents(projectId)]);
		const state = this._state.get(projectId)!;
		return {
			session: {
				sessionId: projectId,
				projectId,
				status: getSharedStatus(metadata, state.busy),
				error: metadata.failure,
				messages: state.messages,
			},
			history: { before: state.olderCursor },
		};
	}

	/**
	 * Reads the latest events the first time, then follows the cursor while the service says more are
	 * waiting. The loop is bounded and stops when the cursor does not move. Messages merge by identifier.
	 */
	private async _readEvents(projectId: string): Promise<void> {
		const state = this._state.get(projectId) ?? { messages: [], cursor: undefined, olderCursor: undefined, busy: false };
		this._state.set(projectId, state);
		for (let read = 0; read < maxEventReads; read++) {
			const startCursor = state.cursor;
			let events: ICloudProjectsSharedEvents;
			try {
				events = await this._client.getEvents(projectId, startCursor ? { after: startCursor } : { latest: true });
			} catch (error) {
				if (!startCursor || !isStaleCursorError(error)) {
					throw error;
				}
				// The cursor no longer resolves; start over rather than showing a transcript with a gap.
				state.messages = [];
				state.cursor = undefined;
				state.olderCursor = undefined;
				state.busy = false;
				events = await this._client.getEvents(projectId, { latest: true });
			}
			const isLatestRead = !state.cursor;
			for (const message of events.messages) {
				const index = state.messages.findIndex(existing => existing.id === message.id);
				if (index >= 0) {
					state.messages[index] = message;
				} else {
					state.messages.push(message);
				}
			}
			state.cursor = events.cursor ?? state.cursor;
			if (isLatestRead) {
				state.olderCursor = events.olderCursor;
			}
			if (events.busy !== undefined) {
				state.busy = events.busy;
			}
			if (!events.more || !events.cursor || events.cursor === startCursor) {
				return;
			}
		}
	}

	async getHistoryPage(projectId: string, cursor: string): Promise<ICloudProjectHistoryPage | undefined> {
		const events = await this._client.getEvents(projectId, { before: cursor });
		const state = this._state.get(projectId);
		if (state) {
			state.olderCursor = events.olderCursor;
		}
		return { messages: events.messages, before: events.olderCursor };
	}

	async restoreMessage(_projectId: string, message: ICloudProjectMessage): Promise<ICloudProjectMessage | undefined> {
		return message;
	}

	async getRecovery(): Promise<ICloudProjectRecovery> {
		return { canReconnect: false, canStartFresh: false, canReplace: false };
	}

	async runRecovery(_projectId: string, _action: CloudProjectsRecoveryAction): Promise<void> { }

	async restore(): Promise<void> { }

	async sendCommand(projectId: string, command: ICloudProjectsCommand): Promise<void> {
		if (command.kind === CloudProjectsCommandKind.Cancel) {
			this._metadata.delete(projectId);
			await this._client.abort(projectId, command.commandId);
			return;
		}
		const text = typeof command.payload.text === 'string' ? command.payload.text : '';
		if (command.kind !== CloudProjectsCommandKind.Send) {
			throw new CloudProjectsApiError(localize('cloudProjects.shared.unsupported', "Shared conversations only accept messages."), 'unsupported_command', undefined, false);
		}
		const problem = validateCloudProjectsSharedMessage(text);
		if (problem) {
			throw new CloudProjectsApiError(problem === 'empty'
				? localize('cloudProjects.shared.empty', "Enter a message to send.")
				: localize('cloudProjects.shared.tooLong', "A message can be at most {0} bytes long.", CLOUD_PROJECTS_SHARED_MAX_MESSAGE_BYTES), 'invalid_message', undefined, false);
		}
		this._metadata.delete(projectId);
		await this._client.sendMessage(projectId, command.commandId, text);
	}

	/** A shared conversation has no sandbox to wake: it is ready when the service answers. */
	async ensureReady(): Promise<ICloudProjectsEnsureReady> {
		return { state: 'ready', replaced: false };
	}

	async getCommandReceipt(commandId: string): Promise<ICloudProjectsCommandReceipt> {
		// The shared service has no receipt endpoint; an unsettled message stays unsettled until the user chooses to retry it.
		return { commandId, status: 'unknown' };
	}

	async uploadAttachment(): Promise<string> {
		throw new CloudProjectsApiError(localize('cloudProjects.shared.noAttachments', "Shared conversations don't accept attachments."), 'unsupported_command', undefined, false);
	}
}
