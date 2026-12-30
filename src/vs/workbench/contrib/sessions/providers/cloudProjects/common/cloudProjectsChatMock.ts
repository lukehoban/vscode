/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CloudProjectsMockProvider, ICloudProjectMessage } from './cloudProjects.js';
import { CloudProjectsRecoveryAction, ICloudProjectsChatBackend, ICloudProjectsCommand, ICloudProjectsCommandReceipt, ICloudProjectsModel } from './cloudProjectsChatApi.js';
import { ICloudProjectChatSnapshot, ICloudProjectHistoryPage, ICloudProjectRecovery } from './cloudProjectsChat.js';

/** Serves the sample coordinator conversation without a service connection. Sending is accepted and goes nowhere. */
export class CloudProjectsMockChatBackend implements ICloudProjectsChatBackend {

	private readonly _provider = new CloudProjectsMockProvider();

	async getSnapshot(sessionId: string): Promise<ICloudProjectChatSnapshot | undefined> {
		const session = await this._provider.getSession(sessionId);
		return session ? { session, history: {} } : undefined;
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

	async sendCommand(_sessionId: string, _command: ICloudProjectsCommand): Promise<void> { }

	async getCommandReceipt(commandId: string): Promise<ICloudProjectsCommandReceipt> {
		return { commandId, status: 'delivered' };
	}

	async uploadAttachment(): Promise<string> {
		return 'mock-attachment';
	}

	async listModels(): Promise<readonly ICloudProjectsModel[]> {
		return [];
	}
}
