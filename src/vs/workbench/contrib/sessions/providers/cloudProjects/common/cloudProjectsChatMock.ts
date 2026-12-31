/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { CloudProjectsMockProvider, ICloudProjectMessage } from './cloudProjects.js';
import { CloudProjectsRecoveryAction, ICloudProjectsChatBackend, ICloudProjectsCommand, ICloudProjectsCommandReceipt, ICloudProjectsEnsureReady } from './cloudProjectsChatApi.js';
import { CloudProjectsCommandKind, ICloudProjectChatSnapshot, ICloudProjectHistoryPage, ICloudProjectRecovery } from './cloudProjectsChat.js';

/** How long after a message the sample reply appears, so it reads like an answer rather than an echo. */
const sampleReplyDelayMs = 1500;

/** A worker that has not said anything yet and is offered other models than its coordinator. The other sample workers can't be read. */
const sampleWorkerSnapshot: ICloudProjectChatSnapshot = {
	session: { sessionId: 'session-review', status: 'idle', parentSessionId: 'session-coordinator', messages: [] },
	history: {},
	modelSelection: {
		current: { id: 'worker-model', name: 'Worker Model' },
		choices: [
			{ id: 'worker-model', name: 'Worker Model' },
			{ id: 'worker-model-small', name: 'Small Worker Model' },
		],
	},
	modelConfig: {
		current: { reasoningEffort: 'low' },
		options: [{ modelIds: ['worker-model'], reasoningEffort: { values: ['low', 'high'], labels: { low: 'Low', high: 'High' }, default: 'low' } }],
	},
};

/** Serves the sample coordinator conversation without a service connection. A sent message gets a short sample reply, labelled as one. */
export class CloudProjectsMockChatBackend implements ICloudProjectsChatBackend {

	private readonly _provider = new CloudProjectsMockProvider();
	private readonly _replies: { readonly sessionId: string; readonly dueAt: number; readonly message: ICloudProjectMessage }[] = [];

	constructor(private readonly _now: () => number = Date.now) { }

	async getSnapshot(sessionId: string): Promise<ICloudProjectChatSnapshot | undefined> {
		if (sessionId === sampleWorkerSnapshot.session.sessionId) {
			return { ...sampleWorkerSnapshot, session: { ...sampleWorkerSnapshot.session, messages: this._dueReplies(sessionId) } };
		}
		const session = await this._provider.getSession(sessionId);
		return session ? {
			// A conversation that is waiting for nobody is idle, which is when the model may be changed.
			session: { ...session, status: session.status === 'waiting' ? 'idle' : session.status, messages: [...session.messages, ...this._dueReplies(sessionId)] },
			history: {},
			modelSelection: {
				current: { id: 'auto', name: 'Auto' },
				choices: [
					{ id: 'auto', name: 'Auto' },
					{ id: 'sample-model', name: 'Sample Model' },
					{ id: 'restricted-model', name: 'Restricted Model', unavailableReason: 'Not available for this account.' },
				],
			},
			modelConfig: {
				current: { reasoningEffort: 'medium' },
				options: [{ modelIds: ['sample-model'], reasoningEffort: { values: ['low', 'medium', 'high'], labels: { low: 'Low', medium: 'Medium', high: 'High' }, default: 'medium' } }],
			},
		} : undefined;
	}

	private _dueReplies(sessionId: string): readonly ICloudProjectMessage[] {
		return this._replies.filter(reply => reply.sessionId === sessionId && reply.dueAt <= this._now()).map(reply => reply.message);
	}

	async getHistoryPage(): Promise<ICloudProjectHistoryPage | undefined> {
		return { messages: [] };
	}

	async restoreMessage(_sessionId: string, message: ICloudProjectMessage): Promise<ICloudProjectMessage | undefined> {
		return message;
	}

	async getRecovery(): Promise<ICloudProjectRecovery> {
		return { canReconnect: true, canStartFresh: false, canReplace: false };
	}

	async runRecovery(_sessionId: string, _action: CloudProjectsRecoveryAction): Promise<void> { }

	async restore(): Promise<void> { }

	async sendCommand(sessionId: string, command: ICloudProjectsCommand): Promise<void> {
		if (command.kind !== CloudProjectsCommandKind.Send) {
			return;
		}
		const text = sessionId === sampleWorkerSnapshot.session.sessionId
			? localize('cloudProjects.chat.sampleReply.worker', "This is a sample reply. The worker isn't connected, so nothing was sent.")
			: localize('cloudProjects.chat.sampleReply', "This is a sample reply. The coordinator isn't connected, so nothing was sent.");
		const now = this._now();
		this._replies.push({
			sessionId,
			dueAt: now + sampleReplyDelayMs,
			message: { id: `sample-reply-${command.commandId}`, role: 'assistant', text, createdAt: new Date(now + sampleReplyDelayMs).toISOString(), tools: [], parts: [{ kind: 'text', text }], images: [] },
		});
	}

	async ensureReady(): Promise<ICloudProjectsEnsureReady> {
		return { state: 'ready', replaced: false };
	}

	async getCommandReceipt(commandId: string): Promise<ICloudProjectsCommandReceipt> {
		return { commandId, status: 'delivered' };
	}

	async uploadAttachment(): Promise<string> {
		return 'mock-attachment';
	}
}
