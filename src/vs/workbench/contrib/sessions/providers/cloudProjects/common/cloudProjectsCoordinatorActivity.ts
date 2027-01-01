/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { parseCloudProjectSessionSummary, parseCloudProjectsPage } from './cloudProjectsDataModels.js';
import { cloudProjectsPaths } from './cloudProjectsPaths.js';

/** How many pages of the account's sessions are read to find the coordinators. */
const maxPages = 3;
/** How many coordinators missing from those pages are read on their own in one go. */
const maxSingleReads = 10;
/** How long a coordinator read on its own is left alone before it is read again. */
const singleReadIntervalMs = 5 * 60_000;

/**
 * Reads when coordinator sessions were last active. One list names the sessions of all projects; a coordinator it leaves out is
 * read on its own, a few at a time and not at every poll. Only reads, so no sandbox is resumed.
 */
export class CloudProjectsCoordinatorActivityReader {

	private readonly _readAt = new Map<string, number>();

	constructor(private readonly _api: Pick<CloudProjectsApiClient, 'get'>, private readonly _now: () => number = Date.now) { }

	/** The times found, by coordinator session. Anything that can't be read is left out. */
	async read(coordinatorSessionIds: readonly string[]): Promise<ReadonlyMap<string, string>> {
		const times = new Map<string, string>();
		const missing = new Set(coordinatorSessionIds);
		let cursor: string | undefined;
		try {
			for (let pages = 0; pages < maxPages && missing.size > 0; pages++) {
				const page = parseCloudProjectsPage(await this._api.get<unknown>(cloudProjectsPaths.sessions('active', { cursor })), ['sessions', 'items'], parseCloudProjectSessionSummary);
				for (const { sessionId, updatedAt } of page.items) {
					if (updatedAt && missing.delete(sessionId)) {
						times.set(sessionId, updatedAt);
					}
				}
				if (!page.nextCursor || page.nextCursor === cursor) {
					break;
				}
				cursor = page.nextCursor;
			}
		} catch {
			// The coordinators can still be read on their own.
		}
		const now = this._now();
		const due = [...missing]
			.filter(sessionId => now - (this._readAt.get(sessionId) ?? -Infinity) >= singleReadIntervalMs)
			.slice(0, maxSingleReads);
		await Promise.all(due.map(async sessionId => {
			this._readAt.set(sessionId, now);
			try {
				const updatedAt = parseCloudProjectSessionSummary(await this._api.get<unknown>(cloudProjectsPaths.session(sessionId)))?.updatedAt;
				if (updatedAt) {
					times.set(sessionId, updatedAt);
				}
			} catch {
				// The project's own time stays.
			}
		}));
		return times;
	}
}
