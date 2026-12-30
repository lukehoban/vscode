/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { ICloudProjectsPageParams } from './cloudProjectsPaths.js';
import { ICloudProjectsPage } from './cloudProjectsDataModels.js';
import { classifyCloudProjectsError, CloudProjectErrorKind } from './cloudProjectsManagement.js';

/** What a list that loads from the service is showing. */
export const enum CloudProjectsListStatus {
	Loading = 'loading',
	Ready = 'ready',
	/** The signed-in user cannot read this project. */
	NoAccess = 'noAccess',
	/** There is no signed-in GitHub account. */
	SignedOut = 'signedOut',
	/** The list could not be reached after repeated attempts; shown as unavailable with a retry. */
	Unavailable = 'unavailable',
	/** The project no longer exists. */
	NotFound = 'notFound',
	/** Loading failed; the user can retry. The reason is not shown because it may hold service text. */
	Error = 'error',
}

/**
 * A list read from the service one page at a time. Paging follows `nextCursor` and never the number of rows, since
 * a page may hold any number of rows. Every request only reads, so it never resumes a sandbox.
 */
export abstract class CloudProjectsPagedModel<T> extends Disposable {

	private readonly _onDidChange = this._register(new Emitter<void>());
	readonly onDidChange: Event<void> = this._onDidChange.event;

	private _status = CloudProjectsListStatus.Loading;
	private _items: readonly T[] = [];
	private _nextCursor: string | undefined;
	private _pagesLoaded = 0;
	private _loadingMore = false;
	private _loadMoreFailed = false;
	private _generation = 0;
	private _inFlight: Promise<boolean> | undefined;

	get status(): CloudProjectsListStatus {
		return this._status;
	}

	get items(): readonly T[] {
		return this._items;
	}

	get hasMore(): boolean {
		return this._nextCursor !== undefined;
	}

	get loadingMore(): boolean {
		return this._loadingMore;
	}

	/** Whether the last attempt to load another page failed, which leaves the loaded rows in place. */
	get loadMoreFailed(): boolean {
		return this._loadMoreFailed;
	}

	protected _fireChange(): void {
		this._onDidChange.fire();
	}

	protected abstract _fetch(page: ICloudProjectsPageParams): Promise<ICloudProjectsPage<T>>;

	protected abstract _key(item: T): string;

	/** Maps a failure to the state shown. Unknown failures are generic errors, since their codes may be specific to a client. */
	protected _toStatus(error: unknown): CloudProjectsListStatus {
		switch (classifyCloudProjectsError(error)) {
			case CloudProjectErrorKind.SignedOut: return CloudProjectsListStatus.SignedOut;
			case CloudProjectErrorKind.NotAuthorized: return CloudProjectsListStatus.NoAccess;
			case CloudProjectErrorKind.NotFound: return CloudProjectsListStatus.NotFound;
			default: return CloudProjectsListStatus.Error;
		}
	}

	/** Loads the first page again, discarding every loaded page. */
	async refresh(): Promise<void> {
		const generation = ++this._generation;
		this._loadingMore = false;
		this._loadMoreFailed = false;
		if (this._items.length === 0 || this._status !== CloudProjectsListStatus.Ready) {
			this._status = CloudProjectsListStatus.Loading;
		}
		this._onDidChange.fire();
		try {
			const page = await this._fetch({});
			if (generation !== this._generation) {
				return;
			}
			this._items = dedupe(page.items, this._key);
			this._nextCursor = page.nextCursor;
			this._pagesLoaded = 1;
			this._status = CloudProjectsListStatus.Ready;
		} catch (error) {
			if (generation !== this._generation) {
				return;
			}
			this._status = this._toStatus(error);
			this._items = [];
			this._nextCursor = undefined;
			this._pagesLoaded = 0;
		}
		this._onDidChange.fire();
	}

	/** Loads the page after the last loaded one. */
	async loadMore(): Promise<void> {
		const cursor = this._nextCursor;
		if (cursor === undefined || this._loadingMore) {
			return;
		}
		const generation = this._generation;
		this._loadingMore = true;
		this._loadMoreFailed = false;
		this._onDidChange.fire();
		try {
			const page = await this._fetch({ cursor });
			if (generation !== this._generation) {
				return;
			}
			this._items = dedupe([...this._items, ...page.items], this._key);
			// A cursor that repeats would never end, so it is treated as the end of the list.
			this._nextCursor = page.nextCursor === cursor ? undefined : page.nextCursor;
			this._pagesLoaded++;
		} catch {
			if (generation !== this._generation) {
				return;
			}
			this._loadMoreFailed = true;
		}
		this._loadingMore = false;
		this._onDidChange.fire();
	}

	/** Whether polling for changes is allowed. Overridden by models that must not poll in some states. */
	protected get _canPoll(): boolean {
		return this._status === CloudProjectsListStatus.Ready;
	}

	/**
	 * Looks for rows newer than those loaded by reading the first page again, and keeps the pages loaded so far.
	 * Failures keep what is shown; the next poll or a user refresh recovers.
	 * Resolves to whether the read happened and succeeded.
	 */
	poll(): Promise<boolean> {
		if (!this._canPoll || this._loadingMore || this._inFlight) {
			return Promise.resolve(false);
		}
		const generation = this._generation;
		const run = (async () => {
			try {
				const page = await this._fetch({});
				if (generation !== this._generation || this._loadingMore) {
					return false;
				}
				const known = new Set(this._items.map(this._key));
				const added = page.items.filter(item => !known.has(this._key(item)));
				if (added.length > 0) {
					this._items = dedupe([...added, ...this._items], this._key);
					if (this._pagesLoaded <= 1) {
						this._nextCursor = page.nextCursor;
					}
					this._onDidChange.fire();
				}
				return true;
			} catch {
				// Keep what is shown.
				return false;
			}
		})();
		this._inFlight = run.finally(() => this._inFlight = undefined);
		return this._inFlight;
	}
}

function dedupe<T>(items: readonly T[], key: (item: T) => string): readonly T[] {
	const seen = new Set<string>();
	return items.filter(item => {
		const id = key(item);
		if (seen.has(id)) {
			return false;
		}
		seen.add(id);
		return true;
	});
}
