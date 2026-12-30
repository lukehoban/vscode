/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { URI } from '../../../../../../base/common/uri.js';
import { getCloudProjectsCoordinatorResource } from './cloudProjectsChat.js';
import { ICloudProjectsDataProvider } from './cloudProjectsDataClient.js';
import { localize } from '../../../../../../nls.js';
import { ICloudProjectSessionSummary, isCloudProjectSessionRunning, normalizeCloudProjectSessionTitle } from './cloudProjectsDataModels.js';
import { isCloudProjectWorkerFinished } from './cloudProjectsWorkersPresentation.js';
import { CloudProjectsViewModelBase, CloudProjectsWriteOutcome, toCloudProjectsWriteOutcome } from './cloudProjectsViewModelBase.js';

export type CloudProjectsWorkersView = 'active' | 'archived';

/** The result of archiving every finished worker. */
export interface ICloudProjectsArchiveFinishedResult {
	readonly archived: number;
	readonly failed: readonly { readonly sessionId: string; readonly outcome: CloudProjectsWriteOutcome }[];
}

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

	message(sessionId: string, text: string): Promise<CloudProjectsWriteOutcome> {
		return this._write(`message:${sessionId}:${text}`, commandId => this._provider.sendSessionMessage(sessionId, text, { commandId }));
	}

	rename(sessionId: string, title: string): Promise<CloudProjectsWriteOutcome> {
		const normalized = normalizeCloudProjectSessionTitle(title);
		if (normalized === undefined) {
			return Promise.resolve({ kind: 'failed', message: localize('cloudProjects.worker.invalidTitle', "A title has 1-200 characters.") });
		}
		return this._write(`rename:${sessionId}:${normalized}`, commandId => this._provider.renameSession(sessionId, normalized, { commandId }));
	}

	/** Archiving does not stop a running turn, so the provider cancels it first. */
	archive(worker: ICloudProjectSessionSummary): Promise<CloudProjectsWriteOutcome> {
		return this._write(`archive:${worker.sessionId}`, commandId => this._provider.archiveSession(worker, { commandId }));
	}

	/** The workers that Archive All Finished would archive. */
	getFinishedWorkers(): readonly ICloudProjectSessionSummary[] {
		return this._view === 'active' ? this._workers.filter(isCloudProjectWorkerFinished) : [];
	}

	/**
	 * Archives the given workers one by one. A worker that is running or waiting is skipped, and the
	 * provider is never given a running worker, so nothing is cancelled. A failure does not stop the others.
	 */
	async archiveFinished(workers: readonly ICloudProjectSessionSummary[]): Promise<ICloudProjectsArchiveFinishedResult> {
		let archived = 0;
		const failed: { sessionId: string; outcome: CloudProjectsWriteOutcome }[] = [];
		for (const worker of workers) {
			if (!isCloudProjectWorkerFinished(worker) || isCloudProjectSessionRunning(worker)) {
				continue;
			}
			const result = await this._pendingWrites.run(`archive:${worker.sessionId}`, commandId => this._provider.archiveSession(worker, { commandId }));
			if ('error' in result) {
				failed.push({ sessionId: worker.sessionId, outcome: toCloudProjectsWriteOutcome(result.error) });
			} else {
				archived++;
			}
		}
		await this.refresh();
		return { archived, failed };
	}

	unarchive(sessionId: string): Promise<CloudProjectsWriteOutcome> {
		return this._write(`unarchive:${sessionId}`, commandId => this._provider.unarchiveSession(sessionId, { commandId }));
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
