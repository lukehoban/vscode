/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { createCloudProjectsCommandId } from './cloudProjects.js';
import { ICloudProjectsChatBackend } from './cloudProjectsChatApi.js';
import { CloudProjectsCommandKind, CloudProjectsSendFailure, classifyCloudProjectsSendFailure } from './cloudProjectsChat.js';

/**
 * - `sending`: the request left, no answer yet; it may have been stored.
 * - `unknownOutcome`: the answer was lost or the service failed; it may or may not have been stored.
 * - `accepted`: the service stored it, which is not the same as the coordinator having received it.
 * - `delivered`: the coordinator took it up.
 * - `failed`: the service refused it; the failure says why.
 */
export type CloudProjectsOutboxStatus = 'sending' | 'unknownOutcome' | 'accepted' | 'delivered' | 'failed';

export interface ICloudProjectsOutboxEntry {
	readonly sessionId: string;
	readonly commandId: string;
	readonly kind: CloudProjectsCommandKind;
	readonly payload: Readonly<Record<string, unknown>>;
	readonly createdAt: number;
	readonly status: CloudProjectsOutboxStatus;
	readonly failure?: CloudProjectsSendFailure;
}

export interface ICloudProjectsOutboxStorage {
	load(): readonly ICloudProjectsOutboxEntry[];
	save(entries: readonly ICloudProjectsOutboxEntry[]): void;
}

const maxRetainedSettledEntries = 20;
const settledEntryLifetimeMs = 24 * 60 * 60 * 1000;

/**
 * Persists every command before it leaves, so a message typed while the
 * connection drops is neither lost nor sent twice: whatever is not known to
 * have been refused stays under its original `commandId` until the receipt
 * says what became of it. Nothing here resends on its own; resending is the
 * user's choice, which {@link retry} carries out with the identical body.
 */
export class CloudProjectsOutbox extends Disposable {

	private readonly _onDidChange = this._register(new Emitter<string>());
	/** Fires the session id whose entries changed. */
	readonly onDidChange: Event<string> = this._onDidChange.event;

	private _entries: ICloudProjectsOutboxEntry[];

	constructor(
		private readonly _backend: ICloudProjectsChatBackend,
		private readonly _storage: ICloudProjectsOutboxStorage,
		private readonly _now: () => number = Date.now,
	) {
		super();
		// A command that was in flight when the window closed has an unknown outcome now.
		this._entries = this._storage.load().map(entry => entry.status === 'sending' ? { ...entry, status: 'unknownOutcome' as const } : entry);
	}

	getEntries(sessionId: string): readonly ICloudProjectsOutboxEntry[] {
		return this._entries.filter(entry => entry.sessionId === sessionId);
	}

	/** Stores the command, then sends it. The returned entry is its state afterwards; this never throws for a refusal. */
	async submit(sessionId: string, kind: CloudProjectsCommandKind, payload: Readonly<Record<string, unknown>>): Promise<ICloudProjectsOutboxEntry> {
		const entry: ICloudProjectsOutboxEntry = { sessionId, commandId: createCloudProjectsCommandId(), kind, payload, createdAt: this._now(), status: 'sending' };
		this._entries.push(entry);
		this._persist(sessionId);
		return this._send(entry);
	}

	/** Sends a stored command again, with the same identifier and the identical body. */
	async retry(commandId: string): Promise<ICloudProjectsOutboxEntry | undefined> {
		const entry = this._entries.find(candidate => candidate.commandId === commandId);
		if (!entry || entry.status === 'delivered' || entry.status === 'accepted') {
			return entry;
		}
		return this._send(this._update(entry, { status: 'sending', failure: undefined }));
	}

	/** Forgets a command the user does not want to send after all. */
	discard(commandId: string): void {
		const entry = this._entries.find(candidate => candidate.commandId === commandId);
		if (entry) {
			this._entries = this._entries.filter(candidate => candidate !== entry);
			this._persist(entry.sessionId);
		}
	}

	/** Asks the service what became of commands whose outcome is not settled. Reads only; it resends nothing. */
	async reconcile(sessionId: string): Promise<void> {
		for (const entry of this.getEntries(sessionId)) {
			if (entry.status !== 'unknownOutcome' && entry.status !== 'sending' && entry.status !== 'accepted') {
				continue;
			}
			let receipt;
			try {
				receipt = await this._backend.getCommandReceipt(entry.commandId);
			} catch {
				continue;
			}
			if (receipt.status === 'delivered') {
				this._update(entry, { status: 'delivered', failure: undefined });
			} else if (receipt.status === 'accepted') {
				this._update(entry, { status: 'accepted', failure: undefined });
			} else if (receipt.status === 'rejected') {
				this._update(entry, { status: 'failed', failure: { kind: 'rejected', code: 'rejected', message: receipt.error ?? '' } });
			}
		}
	}

	private async _send(entry: ICloudProjectsOutboxEntry): Promise<ICloudProjectsOutboxEntry> {
		try {
			await this._backend.sendCommand(entry.sessionId, { commandId: entry.commandId, kind: entry.kind, payload: entry.payload });
			return this._update(entry, { status: 'accepted', failure: undefined });
		} catch (error) {
			const failure = classifyCloudProjectsSendFailure(error);
			return this._update(entry, failure.kind === 'unknownOutcome' ? { status: 'unknownOutcome', failure } : { status: 'failed', failure });
		}
	}

	private _update(entry: ICloudProjectsOutboxEntry, change: Partial<ICloudProjectsOutboxEntry>): ICloudProjectsOutboxEntry {
		const updated = { ...entry, ...change };
		const index = this._entries.findIndex(candidate => candidate.commandId === entry.commandId);
		if (index >= 0) {
			this._entries[index] = updated;
		}
		this._persist(entry.sessionId);
		return updated;
	}

	private _persist(sessionId: string): void {
		const cutoff = this._now() - settledEntryLifetimeMs;
		const settled = this._entries.filter(entry => entry.status === 'delivered' || entry.status === 'failed');
		const keep = new Set(settled.filter(entry => entry.createdAt >= cutoff).slice(-maxRetainedSettledEntries));
		this._entries = this._entries.filter(entry => (entry.status !== 'delivered' && entry.status !== 'failed') || keep.has(entry));
		this._storage.save(this._entries);
		this._onDidChange.fire(sessionId);
	}
}
