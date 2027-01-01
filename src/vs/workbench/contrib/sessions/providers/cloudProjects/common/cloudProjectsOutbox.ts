/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable, DisposableMap, toDisposable } from '../../../../../../base/common/lifecycle.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { createCloudProjectsCommandId } from './cloudProjects.js';
import { ICloudProjectsChatBackend } from './cloudProjectsChatApi.js';
import { CloudProjectsCommandKind, CloudProjectsSendFailure, classifyCloudProjectsSendFailure } from './cloudProjectsChat.js';

/**
 * - `queued`: waiting for an earlier message or model change in the same session to be settled.
 * - `sending`: the request left, no answer yet; it may have been stored.
 * - `unknownOutcome`: the answer was lost or the service failed; the receipt is being read.
 * - `retrying`: the session was not ready, so nothing was applied; it is sent again under a new id.
 * - `accepted`: the service stored it, which is not the same as the coordinator having received it.
 * - `delivered`: the coordinator took it up.
 * - `failed`: the service refused it, or retrying ran out; the failure says why.
 * - `abandoned`: the outcome stayed unknown for too long; it can only be dismissed.
 */
export type CloudProjectsOutboxStatus = 'queued' | 'sending' | 'unknownOutcome' | 'retrying' | 'accepted' | 'delivered' | 'failed' | 'abandoned';

export interface ICloudProjectsOutboxEntry {
	readonly sessionId: string;
	readonly commandId: string;
	readonly kind: CloudProjectsCommandKind;
	readonly payload: Readonly<Record<string, unknown>>;
	readonly createdAt: number;
	readonly status: CloudProjectsOutboxStatus;
	readonly failure?: CloudProjectsSendFailure;
	/** When the current unknown outcome or not-ready streak began. */
	readonly since?: number;
	/** How many follow-ups have happened in the current streak, which sets the backoff. */
	readonly attempt?: number;
}

export interface ICloudProjectsOutboxStorage {
	load(): readonly ICloudProjectsOutboxEntry[];
	save(entries: readonly ICloudProjectsOutboxEntry[]): void;
}

const maxRetainedSettledEntries = 20;
const settledEntryLifetimeMs = 24 * 60 * 60 * 1000;

/** Receipt reads after `accepted` or an unknown outcome: after 5 seconds, backing off to 60 seconds. */
const receiptBackoff = { baseMs: 5_000, maxMs: 60_000 };
/** A message to a session that was not ready is sent again under a new id after 3 seconds, backing off to 120 seconds. */
const notReadyBackoff = { baseMs: 3_000, maxMs: 120_000 };
const unknownOutcomeLimitMs = 10 * 60 * 1000;
const notReadyLimitMs = 5 * 60 * 1000;
const acceptedPollLimitMs = 10 * 60 * 1000;

/** Message sends and model changes go out one at a time in order; the rest may pass them. */
function isOrdered(kind: CloudProjectsCommandKind): boolean {
	return kind === CloudProjectsCommandKind.Send || kind === CloudProjectsCommandKind.SetModel;
}

/** Cancels and model changes are never repeated on their own. */
function mayRepeatAutomatically(kind: CloudProjectsCommandKind): boolean {
	return kind !== CloudProjectsCommandKind.Cancel && kind !== CloudProjectsCommandKind.SetModel;
}

function backoff(attempt: number, policy: { baseMs: number; maxMs: number }): number {
	return Math.min(policy.baseMs * 2 ** attempt, policy.maxMs);
}

const blocksQueue = new Set<CloudProjectsOutboxStatus>(['sending', 'unknownOutcome', 'retrying']);

/**
 * Persists every command before it leaves, so a message typed while the connection drops is neither lost
 * nor sent twice. Whatever is not known to have been refused stays under its original `commandId` until the
 * receipt says what became of it, and is only resent, identically, when the service reports it never
 * arrived. A session that was not ready applied nothing, so that one is sent again under a new id.
 */
export class CloudProjectsOutbox extends Disposable {

	private readonly _onDidChange = this._register(new Emitter<string>());
	/** Fires the session id whose entries changed. */
	readonly onDidChange: Event<string> = this._onDidChange.event;

	private _entries: ICloudProjectsOutboxEntry[];
	private readonly _timers = this._register(new DisposableMap<string>());

	constructor(
		private readonly _backend: ICloudProjectsChatBackend,
		private readonly _storage: ICloudProjectsOutboxStorage,
		private readonly _now: () => number = Date.now,
	) {
		super();
		// A command that was in flight when the window closed has an unknown outcome now.
		this._entries = this._storage.load().map(entry => entry.status === 'sending' ? { ...entry, status: 'unknownOutcome' as const, since: entry.since ?? this._now() } : entry);
	}

	getEntries(sessionId: string): readonly ICloudProjectsOutboxEntry[] {
		return this._entries.filter(entry => entry.sessionId === sessionId);
	}

	/** Whether something is left that {@link reconcile} would follow up, which can send it again. */
	hasUndelivered(sessionId: string): boolean {
		return this.getEntries(sessionId).some(entry => entry.status !== 'delivered' && entry.status !== 'failed' && entry.status !== 'abandoned');
	}

	/** Stores the command, then sends it unless an earlier message is ahead of it. Never throws for a refusal. */
	async submit(sessionId: string, kind: CloudProjectsCommandKind, payload: Readonly<Record<string, unknown>>): Promise<ICloudProjectsOutboxEntry> {
		const waiting = isOrdered(kind) && this._entries.some(entry => entry.sessionId === sessionId && isOrdered(entry.kind) && (entry.status === 'queued' || blocksQueue.has(entry.status)));
		const entry: ICloudProjectsOutboxEntry = { sessionId, commandId: createCloudProjectsCommandId(), kind, payload, createdAt: this._now(), status: waiting ? 'queued' : 'sending' };
		this._entries.push(entry);
		this._persist(sessionId);
		return waiting ? entry : this._send(entry);
	}

	/**
	 * Sends a stored command again on the user's request. An unknown outcome keeps its id and body; a command
	 * the session was not ready for was not applied, so it goes under a new id.
	 */
	async retry(commandId: string): Promise<ICloudProjectsOutboxEntry | undefined> {
		const entry = this._entries.find(candidate => candidate.commandId === commandId);
		if (!entry || entry.status === 'delivered' || entry.status === 'accepted' || entry.status === 'sending') {
			return entry;
		}
		const notApplied = entry.failure?.kind === 'sessionNotReady';
		return this._send(this._update(entry, { status: 'sending', failure: undefined, since: undefined, attempt: undefined }, notApplied ? createCloudProjectsCommandId() : undefined));
	}

	/** Forgets a command the user does not want to send after all. */
	discard(commandId: string): void {
		const entry = this._entries.find(candidate => candidate.commandId === commandId);
		if (entry) {
			this._timers.deleteAndDispose(commandId);
			this._entries = this._entries.filter(candidate => candidate !== entry);
			this._persist(entry.sessionId);
			this._pump(entry.sessionId);
		}
	}

	/** Asks the service what became of commands whose outcome is not settled, and keeps following them up. */
	async reconcile(sessionId: string): Promise<void> {
		for (const entry of this.getEntries(sessionId)) {
			if (entry.status === 'unknownOutcome' || entry.status === 'sending' || entry.status === 'accepted') {
				await this._readReceipt(entry.commandId);
			} else if (entry.status === 'retrying') {
				this._scheduleNotReadyRetry(entry);
			}
		}
		this._pump(sessionId);
	}

	private async _send(entry: ICloudProjectsOutboxEntry): Promise<ICloudProjectsOutboxEntry> {
		try {
			await this._backend.sendCommand(entry.sessionId, { commandId: entry.commandId, kind: entry.kind, payload: entry.payload });
		} catch (error) {
			return this._fail(entry, classifyCloudProjectsSendFailure(error));
		}
		const accepted = this._update(entry, { status: 'accepted', failure: undefined, since: undefined, attempt: undefined });
		this._scheduleReceiptRead(accepted);
		this._pump(entry.sessionId);
		return accepted;
	}

	private _fail(entry: ICloudProjectsOutboxEntry, failure: CloudProjectsSendFailure): ICloudProjectsOutboxEntry {
		const now = this._now();
		if (failure.kind === 'unknownOutcome') {
			const updated = this._update(entry, { status: 'unknownOutcome', failure, since: entry.since ?? now });
			this._scheduleReceiptRead(updated);
			return updated;
		}
		if (failure.kind === 'sessionNotReady' && mayRepeatAutomatically(entry.kind)) {
			const since = entry.since ?? now;
			if (now - since < notReadyLimitMs) {
				const updated = this._update(entry, { status: 'retrying', failure, since });
				this._scheduleNotReadyRetry(updated);
				return updated;
			}
		}
		const updated = this._update(entry, { status: 'failed', failure, since: undefined, attempt: undefined });
		this._pump(entry.sessionId);
		return updated;
	}

	private _scheduleNotReadyRetry(entry: ICloudProjectsOutboxEntry): void {
		const attempt = entry.attempt ?? 0;
		this._schedule(entry.commandId, backoff(attempt, notReadyBackoff), () => {
			const current = this._entries.find(candidate => candidate.commandId === entry.commandId);
			if (current?.status === 'retrying') {
				// Nothing was applied, so the message goes out under a new id.
				void this._send(this._update(current, { status: 'sending', attempt: attempt + 1 }, createCloudProjectsCommandId()));
			}
		});
	}

	private _scheduleReceiptRead(entry: ICloudProjectsOutboxEntry): void {
		const attempt = entry.attempt ?? 0;
		this._schedule(entry.commandId, backoff(attempt, receiptBackoff), () => {
			const current = this._entries.find(candidate => candidate.commandId === entry.commandId);
			if (current && (current.status === 'accepted' || current.status === 'unknownOutcome')) {
				void this._readReceipt(current.commandId, attempt + 1);
			}
		});
	}

	private async _readReceipt(commandId: string, attempt = 0): Promise<void> {
		const entry = this._entries.find(candidate => candidate.commandId === commandId);
		if (!entry) {
			return;
		}
		const now = this._now();
		let receipt;
		try {
			receipt = await this._backend.getCommandReceipt(commandId);
		} catch {
			receipt = undefined;
		}
		const current = this._entries.find(candidate => candidate.commandId === commandId);
		if (!current) {
			return;
		}
		switch (receipt?.status) {
			case 'delivered':
				this._update(current, { status: 'delivered', failure: undefined, since: undefined, attempt: undefined });
				this._pump(current.sessionId);
				return;
			case 'rejected': {
				const failure = classifyCloudProjectsSendFailure(new CloudProjectsApiError(receipt.error ?? '', receipt.errorCode ?? 'rejected', 200, false));
				this._fail(current, failure.kind === 'unknownOutcome' ? { kind: 'rejected', code: 'rejected', message: receipt.error ?? '' } : failure);
				return;
			}
			case 'notFound':
				// The command never arrived, so the identical request can go again under the same id.
				if (current.status === 'unknownOutcome') {
					void this._send(this._update(current, { status: 'sending' }));
					return;
				}
				break;
		}
		const since = current.since ?? now;
		const limit = current.status === 'accepted' ? acceptedPollLimitMs : unknownOutcomeLimitMs;
		if (now - since >= limit) {
			if (current.status === 'unknownOutcome') {
				this._update(current, { status: 'abandoned' });
				this._pump(current.sessionId);
			}
			return;
		}
		const next = this._update(current, { since, attempt });
		this._scheduleReceiptRead(next);
	}

	/** Sends the next waiting message once nothing ahead of it is still unsettled. */
	private _pump(sessionId: string): void {
		const ordered = this._entries.filter(entry => entry.sessionId === sessionId && isOrdered(entry.kind));
		if (ordered.some(entry => blocksQueue.has(entry.status))) {
			return;
		}
		const next = ordered.find(entry => entry.status === 'queued');
		if (next) {
			void this._send(this._update(next, { status: 'sending' }));
		}
	}

	private _schedule(key: string, delayMs: number, callback: () => void): void {
		const handle = setTimeout(() => {
			this._timers.deleteAndDispose(key);
			callback();
		}, delayMs);
		this._timers.set(key, toDisposable(() => clearTimeout(handle)));
	}

	private _update(entry: ICloudProjectsOutboxEntry, change: Partial<ICloudProjectsOutboxEntry>, newCommandId?: string): ICloudProjectsOutboxEntry {
		const updated = { ...entry, ...change, ...(newCommandId ? { commandId: newCommandId } : {}) };
		const index = this._entries.findIndex(candidate => candidate.commandId === entry.commandId);
		if (index >= 0) {
			this._entries[index] = updated;
		}
		if (newCommandId) {
			this._timers.deleteAndDispose(entry.commandId);
		}
		this._persist(entry.sessionId);
		return updated;
	}

	private _persist(sessionId: string): void {
		const isSettled = (entry: ICloudProjectsOutboxEntry) => entry.status === 'delivered' || entry.status === 'failed';
		const cutoff = this._now() - settledEntryLifetimeMs;
		const keep = new Set(this._entries.filter(isSettled).filter(entry => entry.createdAt >= cutoff).slice(-maxRetainedSettledEntries));
		this._entries = this._entries.filter(entry => !isSettled(entry) || keep.has(entry));
		this._storage.save(this._entries);
		this._onDidChange.fire(sessionId);
	}
}
