/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { URI } from '../../../../../../base/common/uri.js';
import { getCloudProjectsCoordinatorResource } from './cloudProjectsChat.js';
import { ICloudProjectsDataProvider } from './cloudProjectsDataClient.js';
import { ICloudProjectSessionSummary, isCloudProjectSessionRunning } from './cloudProjectsDataModels.js';
import { CloudProjectsViewModelBase, CloudProjectsWriteOutcome, toCloudProjectsWriteOutcome } from './cloudProjectsViewModelBase.js';

export type CloudProjectsWorkersView = 'active' | 'archived';

/** The worker sessions of one project's coordinator. */
export class CloudProjectsWorkersModel extends CloudProjectsViewModelBase {
	private _view: CloudProjectsWorkersView = 'active';
	private _workers: readonly ICloudProjectSessionSummary[] = [];

	constructor(
		private readonly _provider: ICloudProjectsDataProvider,
		readonly coordinatorSessionId: string,
	) {
		super();
	}

	get view(): CloudProjectsWorkersView {
		return this._view;
	}

	get workers(): readonly ICloudProjectSessionSummary[] {
		return this._workers;
	}

	async setView(view: CloudProjectsWorkersView): Promise<void> {
		this._view = view;
		await this.refresh();
	}

	async refresh(): Promise<void> {
		const view = this._view;
		await this._load(async () => {
			const workers = await this._provider.listCoordinatorWorkers(this.coordinatorSessionId, view);
			if (view === this._view) {
				this._workers = workers;
			}
		});
	}

	/**
	 * The chat resource of a worker. Opening it only reads the conversation;
	 * the sandbox starts when the user sends input.
	 */
	getChatResource(worker: Pick<ICloudProjectSessionSummary, 'sessionId'>): URI {
		return getCloudProjectsCoordinatorResource(worker.sessionId);
	}

	isRunning(worker: ICloudProjectSessionSummary): boolean {
		return isCloudProjectSessionRunning(worker);
	}

	startWorker(prompt: string, repositoryId?: string): Promise<CloudProjectsWriteOutcome> {
		return this._write(`start:${repositoryId ?? ''}:${prompt}`, commandId => this._provider.startWorker(this.coordinatorSessionId, prompt, repositoryId, { commandId }));
	}

	message(sessionId: string, text: string): Promise<CloudProjectsWriteOutcome> {
		return this._write(`message:${sessionId}:${text}`, commandId => this._provider.sendSessionMessage(sessionId, text, { commandId }));
	}

	rename(sessionId: string, title: string): Promise<CloudProjectsWriteOutcome> {
		return this._write(`rename:${sessionId}:${title}`, commandId => this._provider.renameSession(sessionId, title, { commandId }));
	}

	/** Archiving does not stop a running turn, so the provider cancels it first. */
	archive(worker: ICloudProjectSessionSummary): Promise<CloudProjectsWriteOutcome> {
		return this._write(`archive:${worker.sessionId}`, commandId => this._provider.archiveSession(worker, { commandId }));
	}

	close(sessionId: string): Promise<CloudProjectsWriteOutcome> {
		return this._write(`close:${sessionId}`, commandId => this._provider.closeSession(sessionId, { commandId }));
	}

	private async _write(key: string, write: (commandId: string) => Promise<unknown>): Promise<CloudProjectsWriteOutcome> {
		const result = await this._pendingWrites.run(key, write);
		if ('error' in result) {
			const outcome = toCloudProjectsWriteOutcome(result.error);
			if (outcome.kind !== 'unknown') {
				await this.refresh();
			}
			return outcome;
		}
		await this.refresh();
		return { kind: 'done' };
	}
}
