/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { createCloudProjectsRequestId, ICloudProjectMessage, ICloudProjectsHistorySlice, restoreShortenedCloudProjectMessage } from './cloudProjects.js';
import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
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

export type CloudProjectsCommandReceiptStatus = 'accepted' | 'delivered' | 'rejected' | 'unknown';

export interface ICloudProjectsCommandReceipt {
	readonly commandId: string;
	readonly status: CloudProjectsCommandReceiptStatus;
	readonly error?: string;
}

export interface ICloudProjectsModel {
	readonly id: string;
	readonly name: string;
	readonly description?: string;
}

export type CloudProjectsRecoveryAction = 'reconnect' | 'fresh' | 'replacement';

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
	sendCommand(sessionId: string, command: ICloudProjectsCommand): Promise<void>;
	getCommandReceipt(commandId: string): Promise<ICloudProjectsCommandReceipt>;
	uploadAttachment(contentType: string, data: Uint8Array): Promise<string>;
	listModels(): Promise<readonly ICloudProjectsModel[]>;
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

const deliveredStatuses = new Set(['delivered', 'consumed', 'applied', 'completed', 'processed']);
const rejectedStatuses = new Set(['rejected', 'failed', 'refused', 'expired']);

/** Reads the model catalog tolerantly: a list or `{models}`, entries without a name fall back to their id, entries without an id are skipped. */
export function parseCloudProjectsModels(value: unknown): readonly ICloudProjectsModel[] {
	const list = Array.isArray(value) ? value : asRecord(value)?.models;
	if (!Array.isArray(list)) {
		return [];
	}
	const seen = new Set<string>();
	const models: ICloudProjectsModel[] = [];
	for (const entry of list) {
		const record = asRecord(entry);
		const id = typeof entry === 'string' ? entry : typeof record?.id === 'string' ? record.id : undefined;
		if (!id || seen.has(id)) {
			continue;
		}
		seen.add(id);
		const name = [record?.name, record?.displayName, record?.label].find((candidate): candidate is string => typeof candidate === 'string' && !!candidate);
		models.push({ id, name: name ?? id, description: typeof record?.description === 'string' ? record.description : undefined });
	}
	return models;
}

export function parseCloudProjectsCommandReceipt(commandId: string, value: unknown): ICloudProjectsCommandReceipt {
	const record = asRecord(value);
	const receipt = asRecord(record?.receipt) ?? record;
	const status = typeof receipt?.status === 'string' ? receipt.status.toLowerCase() : '';
	const error = asRecord(receipt?.error);
	return {
		commandId,
		status: deliveredStatuses.has(status) ? 'delivered' : rejectedStatuses.has(status) ? 'rejected' : status === 'accepted' ? 'accepted' : 'unknown',
		error: typeof error?.message === 'string' ? error.message : typeof receipt?.error === 'string' ? receipt.error : undefined,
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

	async runRecovery(sessionId: string, action: CloudProjectsRecoveryAction): Promise<void> {
		const path = action === 'reconnect' ? 'reconnect' : action === 'replacement' ? 'replacement' : 'ensure-ready';
		await this.api.write(`sessions/${encodeURIComponent(sessionId)}/${path}`, { requestId: createCloudProjectsRequestId(), ...(action === 'fresh' ? { fresh: true } : {}) }, { idField: 'requestId' });
	}

	async restore(sessionId: string): Promise<void> {
		await this.api.write(`sessions/${encodeURIComponent(sessionId)}/restore`, { requestId: createCloudProjectsRequestId() }, { idField: 'requestId' });
	}

	async sendCommand(sessionId: string, command: ICloudProjectsCommand): Promise<void> {
		await this.api.write(`sessions/${encodeURIComponent(sessionId)}/commands`, { commandId: command.commandId, kind: command.kind, payload: command.payload });
	}

	async getCommandReceipt(commandId: string): Promise<ICloudProjectsCommandReceipt> {
		try {
			return parseCloudProjectsCommandReceipt(commandId, await this.api.get<unknown>(`commands/${encodeURIComponent(commandId)}`));
		} catch (error) {
			if (error instanceof CloudProjectsApiError && error.status === 404) {
				return { commandId, status: 'unknown' };
			}
			throw error;
		}
	}

	async uploadAttachment(contentType: string, data: Uint8Array): Promise<string> {
		const result = asRecord(await this.api.postRaw<unknown>('attachments', contentType, data));
		const id = result?.attachmentId ?? result?.id;
		if (typeof id !== 'string' || !id) {
			throw new CloudProjectsApiError('The Cloud Projects attachment response was invalid.', 'invalid_response', undefined, false);
		}
		return id;
	}

	async listModels(): Promise<readonly ICloudProjectsModel[]> {
		return parseCloudProjectsModels(await this.api.get<unknown>('copilot-models'));
	}
}
