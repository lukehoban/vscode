/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter } from '../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { ICloudProjectRepository } from './cloudProjects.js';
import { ICloudProjectActivityNames, ICloudProjectActivitySession, isCloudProjectRepositoryTitle } from './cloudProjectsActivity.js';
import { ICloudProjectsWorkerList } from './cloudProjectsDataModels.js';

/**
 * The names of workers whose activity has none. The activity reports a worker without a name under its repository's name, so the
 * project's worker list is read for it: only when a row needs it, and once for the same rows.
 */
export class CloudProjectActivityNames extends Disposable implements ICloudProjectActivityNames {

	private readonly _onDidChange = this._register(new Emitter<void>());
	readonly onDidChange = this._onDidChange.event;

	private readonly _asked = new Set<string>();
	private readonly _titles = new Map<string, string>();
	private _reading = false;

	constructor(
		readonly repositories: readonly ICloudProjectRepository[],
		private readonly _readWorkers: () => Promise<ICloudProjectsWorkerList>,
	) {
		super();
	}

	get workerTitles(): ReadonlyMap<string, string> {
		return this._titles;
	}

	async update(sessions: readonly ICloudProjectActivitySession[]): Promise<void> {
		const unnamed = sessions.filter(session => !session.archived && !this._asked.has(session.sessionId) && (!session.title || isCloudProjectRepositoryTitle(session.title, session, this.repositories)));
		if (this._reading || unnamed.length === 0) {
			return;
		}
		this._reading = true;
		try {
			for (const session of unnamed) {
				this._asked.add(session.sessionId);
			}
			const { workers } = await this._readWorkers();
			let changed = false;
			for (const { sessionId, title } of workers) {
				if (title && this._titles.get(sessionId) !== title) {
					this._titles.set(sessionId, title);
					changed = true;
				}
			}
			if (changed && !this._store.isDisposed) {
				this._onDidChange.fire();
			}
		} catch {
			// Without a name the row falls back to what the activity says; the next read of the activity tries again.
			for (const session of unnamed) {
				this._asked.delete(session.sessionId);
			}
		} finally {
			this._reading = false;
		}
	}
}
