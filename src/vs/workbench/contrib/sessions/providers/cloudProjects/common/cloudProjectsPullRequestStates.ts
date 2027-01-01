/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { disposableTimeout, Limiter } from '../../../../../../base/common/async.js';
import { CancellationToken, CancellationTokenSource } from '../../../../../../base/common/cancellation.js';
import { Emitter } from '../../../../../../base/common/event.js';
import { Disposable, toDisposable } from '../../../../../../base/common/lifecycle.js';
import { ICloudProjectOpenPullRequest } from './cloudProjectsNeedsAttention.js';

/** What GitHub says about one pull request. */
export interface ICloudProjectPullRequestDetails {
	readonly state: 'open' | 'merged' | 'closed';
	readonly title?: string;
	readonly isDraft?: boolean;
}

/** Reads pull requests from GitHub, or from the sample data. Reading never asks the user to sign in. */
export interface ICloudProjectPullRequestReader {
	/** Rejects when the pull request can't be read. */
	read(owner: string, repository: string, number: number, token: CancellationToken): Promise<ICloudProjectPullRequestDetails>;
}

/** Thrown by a reader when GitHub asks to slow down, so the rest of the batch is not sent. */
export class CloudProjectPullRequestRateLimitError extends Error { }

/** The pull requests to check, split by what is known about them. */
export interface ICloudProjectPullRequestGroups {
	/** Confirmed open, with the title GitHub gave. */
	readonly open: ReadonlyArray<ICloudProjectOpenPullRequest & { readonly isDraft?: boolean }>;
	/** Could not be read, so whether they are open is unknown. */
	readonly unreadable: readonly ICloudProjectOpenPullRequest[];
	/** How many are being read and have no answer yet. */
	readonly checking: number;
	/** How many wait for the user to ask for more. */
	readonly unchecked: number;
}

interface IEntry {
	readonly details: ICloudProjectPullRequestDetails | undefined;
	readonly readAt: number;
}

const batchSize = 20;
const concurrentReads = 4;
const staleAfterMs = 2 * 60_000;
const readTimeoutMs = 30_000;

/**
 * Whether the pull requests named by a project's outputs are open, as GitHub says. The service does not always report
 * a merge, so its outputs alone can't tell. Reads are bounded: a few at a time, a limited number until the user asks
 * for more, and not again until the answer is old. A merged pull request is never read twice.
 */
export class CloudProjectPullRequestStates extends Disposable {

	private readonly _onDidChange = this._register(new Emitter<void>());
	/** Fires when an answer arrived. */
	readonly onDidChange = this._onDidChange.event;

	private readonly _entries = new Map<string, IEntry>();
	private readonly _reading = new Set<string>();
	private readonly _source = new CancellationTokenSource();
	private readonly _limiter = this._register(new Limiter<void>(concurrentReads));
	private _limit = batchSize;

	constructor(
		private readonly _getReader: () => ICloudProjectPullRequestReader,
		private readonly _now: () => number = Date.now,
	) {
		super();
		this._register(toDisposable(() => this._source.dispose(true)));
	}

	/** Reads what is not known or old. With `force` every answer that can still change is read again. */
	async check(pullRequests: readonly ICloudProjectOpenPullRequest[], force = false): Promise<void> {
		const token = this._source.token;
		const due = pullRequests.slice(0, this._limit).filter(({ url }) => {
			const entry = this._entries.get(url);
			return !this._reading.has(url) && (!entry || entry.details?.state !== 'merged' && (force || this._now() - entry.readAt >= staleAfterMs));
		});
		if (due.length === 0) {
			return;
		}
		const batch = { stopped: false };
		for (const { url } of due) {
			this._reading.add(url);
			if (force && !this._entries.get(url)?.details) {
				this._entries.delete(url);
			}
		}
		await Promise.all(due.map(pullRequest => this._limiter.queue(() => this._read(pullRequest, batch, token))));
	}

	/** Lets the next pull requests be read, which {@link check} then does. */
	allowMore(): void {
		this._limit += batchSize;
	}

	/** The title GitHub gave, when the pull request was read. */
	getTitle(url: string): string | undefined {
		return this._entries.get(url)?.details?.title;
	}

	group(pullRequests: readonly ICloudProjectOpenPullRequest[]): ICloudProjectPullRequestGroups {
		const open: (ICloudProjectOpenPullRequest & { readonly isDraft?: boolean })[] = [];
		const unreadable: ICloudProjectOpenPullRequest[] = [];
		let checking = 0;
		let unchecked = 0;
		for (const pullRequest of pullRequests) {
			const entry = this._entries.get(pullRequest.url);
			if (!entry) {
				this._reading.has(pullRequest.url) ? checking++ : unchecked++;
			} else if (!entry.details) {
				unreadable.push(pullRequest);
			} else if (entry.details.state === 'open') {
				const title = entry.details.title || pullRequest.title;
				open.push({ ...pullRequest, title, label: title || pullRequest.label, isDraft: entry.details.isDraft });
			}
		}
		return { open, unreadable, checking, unchecked };
	}

	private async _read(pullRequest: ICloudProjectOpenPullRequest, batch: { stopped: boolean }, token: CancellationToken): Promise<void> {
		let details: ICloudProjectPullRequestDetails | undefined;
		const [owner, repository] = pullRequest.repository?.split('/') ?? [];
		if (!batch.stopped && !token.isCancellationRequested && owner && repository && pullRequest.number) {
			// A read that never answers must not keep the others waiting.
			const source = new CancellationTokenSource(token);
			const timer = disposableTimeout(() => source.cancel(), readTimeoutMs);
			try {
				details = await this._getReader().read(owner, repository, pullRequest.number, source.token);
			} catch (error) {
				batch.stopped ||= error instanceof CloudProjectPullRequestRateLimitError;
			} finally {
				timer.dispose();
				source.dispose();
			}
		}
		this._reading.delete(pullRequest.url);
		if (!token.isCancellationRequested) {
			this._entries.set(pullRequest.url, { details, readAt: this._now() });
			this._onDidChange.fire();
		}
	}
}
