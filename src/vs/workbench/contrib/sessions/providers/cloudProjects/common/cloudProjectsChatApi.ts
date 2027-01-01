/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { createCloudProjectsCommandId, createCloudProjectsRequestId, ICloudProjectMessage, ICloudProjectsHistorySlice, restoreShortenedCloudProjectMessage } from './cloudProjects.js';
import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { cloudProjectsPaths } from './cloudProjectsPaths.js';
import {
	CloudProjectsCommandKind,
	ICloudProjectChatSnapshot,
	ICloudProjectHistoryPage,
	ICloudProjectRecovery,
	parseCloudProjectChatSnapshot,
	parseCloudProjectHistoryPage,
	parseCloudProjectRecovery,
} from './cloudProjectsChat.js';

export interface ICloudProjectsCommand {
	readonly commandId: string;
	readonly kind: CloudProjectsCommandKind;
	readonly payload: Readonly<Record<string, unknown>>;
}

/** `notFound` is the service's `command_not_found`: the command never arrived, so resending it is safe. */
export type CloudProjectsCommandReceiptStatus = 'accepted' | 'delivered' | 'rejected' | 'unknown' | 'notFound';

export interface ICloudProjectsCommandReceipt {
	readonly commandId: string;
	readonly status: CloudProjectsCommandReceiptStatus;
	readonly error?: string;
	readonly errorCode?: string;
}

export type CloudProjectsRecoveryAction = 'reconnect' | 'fresh' | 'replacement';

/** The reply to an ensure-ready request. Unknown states count as unavailable; `replaced` means the project's coordinator changed. */
export interface ICloudProjectsEnsureReady {
	readonly state: 'ready' | 'recovering' | 'unavailable';
	readonly retryAfterMs?: number;
	readonly replaced: boolean;
}

/** The coordinator conversation operations the chat needs. Reads never wake a sandbox; only {@link sendCommand} may. */
export interface ICloudProjectsChatBackend {
	getSnapshot(sessionId: string): Promise<ICloudProjectChatSnapshot | undefined>;
	getHistoryPage(sessionId: string, cursor: string): Promise<ICloudProjectHistoryPage | undefined>;
	/** Rebuilds a shortened message from its verified history slices; the message itself when it is whole. */
	restoreMessage(sessionId: string, message: ICloudProjectMessage): Promise<ICloudProjectMessage | undefined>;
	getRecovery(sessionId: string): Promise<ICloudProjectRecovery>;
	runRecovery(sessionId: string, action: CloudProjectsRecoveryAction): Promise<void>;
	/** Restores an archived session. */
	restore(sessionId: string): Promise<void>;
	/** Resolves once the service accepted the command; a refusal, even one reported with HTTP 200, is thrown. */
	sendCommand(sessionId: string, command: ICloudProjectsCommand): Promise<void>;
	/** Asks whether the session's coordinator can take commands. Waking a sandbox is the service's decision. */
	ensureReady(sessionId: string): Promise<ICloudProjectsEnsureReady>;
	getCommandReceipt(commandId: string): Promise<ICloudProjectsCommandReceipt>;
	uploadAttachment(contentType: string, data: Uint8Array): Promise<string>;
}

function asRecord(value: unknown): Record<string, unknown> | undefined {
	return typeof value === 'object' && value !== null && !Array.isArray(value) ? value as Record<string, unknown> : undefined;
}

function parseSlice(value: unknown): ICloudProjectsHistorySlice {
	const record = asRecord(value);
	if (!record || typeof record.cursor !== 'string' || typeof record.data !== 'string') {
		throw new CloudProjectsApiError('The Cloud Projects history content was invalid.', 'invalid_response', undefined, false);
	}
	return {
		cursor: record.cursor,
		data: record.data,
		nextCursor: typeof record.nextCursor === 'string' && record.nextCursor ? record.nextCursor : undefined,
	};
}

const deliveredStatuses = new Set(['completed', 'delivered']);
const rejectedStatuses = new Set(['rejected']);

export function parseCloudProjectsCommandReceipt(commandId: string, value: unknown): ICloudProjectsCommandReceipt {
	const record = asRecord(value);
	const receipt = asRecord(record?.receipt) ?? record;
	const status = typeof receipt?.status === 'string' ? receipt.status.toLowerCase() : '';
	const error = asRecord(receipt?.error);
	return {
		commandId,
		status: deliveredStatuses.has(status) ? 'delivered' : rejectedStatuses.has(status) ? 'rejected' : status === 'accepted' ? 'accepted' : 'unknown',
		error: typeof error?.message === 'string' ? error.message : typeof receipt?.error === 'string' ? receipt.error : undefined,
		errorCode: typeof error?.code === 'string' ? error.code : undefined,
	};
}

/** Talks to the service over HTTP; the transport keeps every write idempotent by `commandId`. */
export class CloudProjectsChatClient implements ICloudProjectsChatBackend {
	constructor(private readonly api: CloudProjectsApiClient) { }

	async getSnapshot(sessionId: string): Promise<ICloudProjectChatSnapshot | undefined> {
		return parseCloudProjectChatSnapshot(await this.api.get<unknown>(`sessions/${encodeURIComponent(sessionId)}`));
	}

	async getHistoryPage(sessionId: string, cursor: string): Promise<ICloudProjectHistoryPage | undefined> {
		return parseCloudProjectHistoryPage(await this.api.get<unknown>(`sessions/${encodeURIComponent(sessionId)}/history?cursor=${encodeURIComponent(cursor)}`));
	}

	async restoreMessage(sessionId: string, message: ICloudProjectMessage): Promise<ICloudProjectMessage | undefined> {
		if (!message.content) {
			return message;
		}
		return restoreShortenedCloudProjectMessage(message.content, async cursor =>
			parseSlice(await this.api.get<unknown>(`sessions/${encodeURIComponent(sessionId)}/history/content?cursor=${encodeURIComponent(cursor)}`)));
	}

	async getRecovery(sessionId: string): Promise<ICloudProjectRecovery> {
		return parseCloudProjectRecovery(await this.api.get<unknown>(`sessions/${encodeURIComponent(sessionId)}/recovery`));
	}

	/** Which actions are allowed is the caller's decision, from the recovery options; this sends exactly what the contract defines. */
	async runRecovery(sessionId: string, action: CloudProjectsRecoveryAction): Promise<void> {
		const commandId = createCloudProjectsCommandId();
		if (action === 'replacement') {
			await this.api.write(cloudProjectsPaths.sessionReplacement(sessionId), { commandId, confirmed: true });
		} else {
			await this.api.write(cloudProjectsPaths.sessionReconnect(sessionId), { commandId, ...(action === 'fresh' ? { fresh: true } : {}) });
		}
	}

	async restore(sessionId: string): Promise<void> {
		await this.api.write(`sessions/${encodeURIComponent(sessionId)}/restore`, { requestId: createCloudProjectsRequestId() }, { idField: 'requestId' });
	}

	async sendCommand(sessionId: string, command: ICloudProjectsCommand): Promise<void> {
		const response = await this.api.write<unknown>(`sessions/${encodeURIComponent(sessionId)}/commands`, { commandId: command.commandId, kind: command.kind, payload: command.payload });
		const receipt = parseCloudProjectsCommandReceipt(command.commandId, response);
		if (receipt.status === 'rejected') {
			throw new CloudProjectsApiError(receipt.error ?? '', receipt.errorCode ?? 'rejected', 200, false);
		}
	}

	async ensureReady(sessionId: string): Promise<ICloudProjectsEnsureReady> {
		const record = asRecord(await this.api.write<unknown>(`sessions/${encodeURIComponent(sessionId)}/ensure-ready`, {}, { idField: 'none' }));
		const state = typeof record?.state === 'string' ? record.state : 'unavailable';
		return {
			state: state === 'ready' || state === 'recovering' ? state : 'unavailable',
			retryAfterMs: typeof record?.retryAfterMs === 'number' && record.retryAfterMs >= 0 ? record.retryAfterMs : undefined,
			replaced: record?.replaced === true,
		};
	}

	async getCommandReceipt(commandId: string): Promise<ICloudProjectsCommandReceipt> {
		try {
			return parseCloudProjectsCommandReceipt(commandId, await this.api.get<unknown>(`commands/${encodeURIComponent(commandId)}`));
		} catch (error) {
			if (error instanceof CloudProjectsApiError && (error.code === 'command_not_found' || error.status === 404)) {
				return { commandId, status: 'notFound' };
			}
			throw error;
		}
	}

	async uploadAttachment(contentType: string, data: Uint8Array): Promise<string> {
		const result = asRecord(await this.api.postRaw<unknown>('attachments', contentType, data));
		const id = result?.id ?? result?.attachmentId;
		if (typeof id !== 'string' || !id) {
			throw new CloudProjectsApiError('The Cloud Projects attachment response was invalid.', 'invalid_response', undefined, false);
		}
		return id;
	}
}
