/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { ICloudProjectMessage } from './cloudProjects.js';

/** How often a conversation whose tab is hidden is read while a turn runs, so its completion and Needs you status still show. */
export const CLOUD_PROJECTS_HIDDEN_WORKING_POLL_MS = 15_000;

export interface ICloudProjectsPollInput {
	readonly isWorking: boolean;
	readonly windowHidden: boolean;
	readonly windowFocused: boolean;
	/** Whether this conversation's own tab is showing. */
	readonly tabVisible: boolean;
	readonly activeIntervalMs: number;
	readonly idleIntervalMs: number;
	readonly maxIntervalMs: number;
	readonly failures: number;
	readonly retryAfterMs?: number;
}

/** The wait before the next read, or `undefined` when nothing needs reading until the conversation is shown or focused again. */
export function getCloudProjectsPollDelay(input: ICloudProjectsPollInput): number | undefined {
	if (input.windowHidden) {
		return undefined;
	}
	if (!input.isWorking && (!input.windowFocused || !input.tabVisible)) {
		return undefined;
	}
	const base = input.isWorking ? input.activeIntervalMs : input.idleIntervalMs;
	const interval = input.isWorking && !input.tabVisible ? Math.max(base, CLOUD_PROJECTS_HIDDEN_WORKING_POLL_MS) : base;
	const backedOff = Math.min(interval * 2 ** Math.min(input.failures, 10), input.maxIntervalMs);
	return Math.max(backedOff, input.retryAfterMs ?? 0);
}

/** One read shared by every caller within `maxAgeMs`, and by callers that arrive while it is running. A failed read is not kept. */
export class CloudProjectsSharedRead<T> {

	private _pending: Promise<T> | undefined;
	private _value: { readonly value: T; readonly at: number } | undefined;

	constructor(
		private readonly _read: () => Promise<T>,
		private readonly _maxAgeMs: number,
		private readonly _now: () => number = Date.now,
	) { }

	read(): Promise<T> {
		const cached = this._value;
		if (cached && this._now() - cached.at < this._maxAgeMs) {
			return Promise.resolve(cached.value);
		}
		return this._pending ??= this._read().then(value => {
			this._value = { value, at: this._now() };
			return value;
		}).finally(() => {
			this._pending = undefined;
		});
	}
}

const restoreRetryIntervalMs = 60_000;

/**
 * Rebuilds shortened messages and remembers the result for as long as the message's content identity (cursor, size and digest)
 * is the same, so a poll that returns the same messages reads nothing. A failed restore is never final: it is tried again after a while.
 */
export class CloudProjectsMessageRestorer {

	private readonly _restored = new Map<string, ICloudProjectMessage>();
	private readonly _failedAt = new Map<string, number>();

	constructor(
		private readonly _restore: (message: ICloudProjectMessage) => Promise<ICloudProjectMessage | undefined>,
		private readonly _now: () => number = Date.now,
		private readonly _onFailure?: (error: unknown) => void,
	) { }

	/** The whole message, or `undefined` when it could not be restored (now or within the last retry interval). */
	async restore(message: ICloudProjectMessage): Promise<ICloudProjectMessage | undefined> {
		if (!message.content) {
			return message;
		}
		// The cursor is left out: it may be issued again on every read, so it does not identify the content.
		const { bytes, digest } = message.content;
		const key = `${message.id}:${bytes}:${digest}`;
		const cached = this._restored.get(key);
		if (cached) {
			return cached;
		}
		const failedAt = this._failedAt.get(key);
		if (failedAt !== undefined && this._now() - failedAt < restoreRetryIntervalMs) {
			return undefined;
		}
		try {
			const restored = await this._restore(message);
			if (restored) {
				this._restored.set(key, restored);
				this._failedAt.delete(key);
				return restored;
			}
		} catch (error) {
			this._onFailure?.(error);
		}
		this._failedAt.set(key, this._now());
		return undefined;
	}

	clear(): void {
		this._restored.clear();
		this._failedAt.clear();
	}
}
