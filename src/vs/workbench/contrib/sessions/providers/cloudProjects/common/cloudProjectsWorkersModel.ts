/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { hasKey } from '../../../../../../base/common/types.js';
import { URI } from '../../../../../../base/common/uri.js';
import { getCloudProjectsCoordinatorResource } from './cloudProjectsChat.js';
import { ICloudProjectsDataProvider } from './cloudProjectsDataClient.js';
import { localize } from '../../../../../../nls.js';
import { ICloudProjectSessionSummary, isCloudProjectSessionRunning, normalizeCloudProjectSessionTitle } from './cloudProjectsDataModels.js';
import { isCloudProjectWorkerFinished } from './cloudProjectsWorkersPresentation.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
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
	private _complete = true;

	constructor(
		private readonly _provider: ICloudProjectsDataProvider,
		readonly coordinatorSessionId: string,
		readonly projectId: string,
	) {
		super();
	}

	get view(): CloudProjectsWorkersView {
		return this._view;
	}

	get workers(): readonly ICloudProjectSessionSummary[] {
		return this._workers;
	}

	/** False when the list was cut short or a page failed, so the workers and any count of them may be incomplete. */
	get complete(): boolean {
		return this._complete;
	}

	async setView(view: CloudProjectsWorkersView): Promise<void> {
		this._view = view;
		await this.refresh();
	}

	async refresh(): Promise<void> {
		const view = this._view;
		await this._load(async () => {
			const list = await this._provider.listProjectWorkers({ projectId: this.projectId, coordinatorSessionId: this.coordinatorSessionId, view });
			if (view === this._view) {
				// The project's route also lists the workers of workers; this view shows the coordinator's own.
				this._workers = list.workers.filter(worker => worker.parentSessionId === undefined || worker.parentSessionId === this.coordinatorSessionId);
				this._complete = list.complete;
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

	/**
	 * Archives the session, stops its current work and releases the issues and pull requests it holds. The same
	 * command identifier is kept while the outcome is unknown or the close was incomplete, so repeating it is safe.
	 */
	async close(worker: Pick<ICloudProjectSessionSummary, 'sessionId'>): Promise<CloudProjectsWriteOutcome> {
		const result = await this._pendingWrites.run(`close:${worker.sessionId}`, commandId => this._provider.closeSession(worker.sessionId, { commandId }));
		// Whatever happened, the session is read again, so the list shows what the service holds.
		const outcome: CloudProjectsWriteOutcome = hasKey(result, { error: true }) ? toCloudProjectsCloseOutcome(result.error) : { kind: 'done', notice: describeCloudProjectSessionClose(result.value.releasedCount) };
		await this.refresh();
		return outcome;
	}

	/** Every active worker of the project, including those of workers, so a descendant's state is known before archiving. */
	private async _readActive(): Promise<readonly ICloudProjectSessionSummary[]> {
		const list = await this._provider.listProjectWorkers({ projectId: this.projectId, coordinatorSessionId: this.coordinatorSessionId, view: 'active' });
		if (!list.complete) {
			// Descendants might be missing from a partial list, and archiving a session archives them too.
			throw new Error('incomplete');
		}
		return list.workers;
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
			latest = await this._readActive();
		} catch {
			return { readFailed: true, archived, skipped, failed };
		}
		let sinceRead = 0;
		// Archiving a session archives its descendants, so they are neither skipped nor counted when their turn comes.
		const archivedWithParent = new Set<string>();
		for (const sessionId of confirmedSessionIds) {
			if (sinceRead >= archiveRereadEvery) {
				try {
					latest = await this._readActive();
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
			if (hasKey(result, { error: true })) {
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
		if (hasKey(result, { error: true })) {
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

/** What Close did, in words. Releasing nothing is not a failure. */
export function describeCloudProjectSessionClose(releasedCount: number): string {
	return releasedCount === 0
		? localize('cloudProjects.worker.closed', "Session closed. It held no issues or pull requests.")
		: localize('cloudProjects.worker.closedReleased', "Session closed. {0} held issues or pull requests were released.", releasedCount);
}

/** Maps a failed Close to what the person is told. The text of the service is never shown. */
export function toCloudProjectsCloseOutcome(error: unknown): CloudProjectsWriteOutcome {
	if (error instanceof CloudProjectsApiError) {
		if (error.code === 'session_close_incomplete') {
			return { kind: 'failed', code: error.code, message: localize('cloudProjects.worker.closeIncomplete', "The session is archived, but some of its issues or pull requests are still held. Close it again to release them.") };
		}
		if (error.code === 'session_etag_conflict' || error.code === 'session_restored') {
			return { kind: 'stale' };
		}
		if (error.status === 404) {
			return error.code === 'gateway_miss'
				? { kind: 'failed', code: error.code, message: localize('cloudProjects.worker.closeUnavailable', "Close isn't available.") }
				: { kind: 'stale' };
		}
	}
	return toCloudProjectsWriteOutcome(error);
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
