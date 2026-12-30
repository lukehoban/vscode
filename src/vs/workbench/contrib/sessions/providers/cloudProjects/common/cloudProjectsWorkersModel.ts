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

/** The result of archiving finished workers. */
export interface ICloudProjectsArchiveFinishedResult {
	/** True when the current workers could not be read; nothing was archived. */
	readonly readFailed: boolean;
	readonly archived: number;
	/** Workers no longer finished, no longer present, or with an unfinished descendant; they were left alone. */
	readonly skipped: readonly string[];
	readonly failed: readonly { readonly sessionId: string; readonly outcome: CloudProjectsWriteOutcome }[];
}

/** How many archives run before the sessions are read again. */
const archiveRereadEvery = 5;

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
	 * Archives the confirmed workers one by one. The sessions are read again first and every few archives, and a worker
	 * is archived only if its latest copy is still finished and so is every descendant, because archiving a session also
	 * archives its descendants. The provider is never given a running worker, so nothing is cancelled.
	 */
	async archiveFinished(confirmedSessionIds: readonly string[]): Promise<ICloudProjectsArchiveFinishedResult> {
		const skipped: string[] = [];
		const failed: { sessionId: string; outcome: CloudProjectsWriteOutcome }[] = [];
		let archived = 0;
		let latest: readonly ICloudProjectSessionSummary[];
		try {
			latest = await this._provider.listSessionSummaries('active');
		} catch {
			return { readFailed: true, archived, skipped, failed };
		}
		let sinceRead = 0;
		// Archiving a session archives its descendants, so they are neither skipped nor counted when their turn comes.
		const archivedWithParent = new Set<string>();
		for (const sessionId of confirmedSessionIds) {
			if (sinceRead >= archiveRereadEvery) {
				try {
					latest = await this._provider.listSessionSummaries('active');
					sinceRead = 0;
				} catch {
					// Keep the last copy; the check below still uses the most recent data read.
				}
			}
			if (archivedWithParent.has(sessionId)) {
				continue;
			}
			const worker = latest.find(session => session.sessionId === sessionId);
			const descendants = worker ? getDescendants(latest, sessionId) : [];
			if (!worker || !isCloudProjectWorkerFinished(worker) || isCloudProjectSessionRunning(worker) || !descendants.every(isCloudProjectWorkerFinished)) {
				skipped.push(sessionId);
				continue;
			}
			const result = await this._pendingWrites.run(`archive:${sessionId}`, commandId => this._provider.archiveSession(worker, { commandId }));
			sinceRead++;
			if ('error' in result) {
				failed.push({ sessionId, outcome: toCloudProjectsWriteOutcome(result.error) });
			} else {
				archived++;
				for (const descendant of descendants) {
					archivedWithParent.add(descendant.sessionId);
				}
			}
		}
		await this.refresh();
		return { readFailed: false, archived, skipped, failed };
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

/** Every session below the given one, following parent links. */
function getDescendants(sessions: readonly ICloudProjectSessionSummary[], sessionId: string): ICloudProjectSessionSummary[] {
	const found: ICloudProjectSessionSummary[] = [];
	const seen = new Set<string>([sessionId]);
	const queue = [sessionId];
	while (queue.length) {
		const parent = queue.shift()!;
		for (const session of sessions) {
			if (session.parentSessionId === parent && !seen.has(session.sessionId)) {
				seen.add(session.sessionId);
				found.push(session);
				queue.push(session.sessionId);
			}
		}
	}
	return found;
}
