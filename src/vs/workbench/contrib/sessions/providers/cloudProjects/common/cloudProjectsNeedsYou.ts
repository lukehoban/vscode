/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../../nls.js';
import { IChatSessionHistoryStatus } from '../../../../../../platform/chat/common/chatSessionHistory.js';

/** How often the count may be read again; the chat's own reads trigger it, so no timer is added. */
const minReadIntervalMs = 30_000;

/**
 * Counts the inbox items of one project that wait on the person, for the coordinator chat. It reads only when
 * asked and at most once per interval, and a failed read hides the count rather than keeping a stale one.
 */
export class CloudProjectsNeedsYou extends Disposable {

	private readonly _onDidChange = this._register(new Emitter<void>());
	readonly onDidChange: Event<void> = this._onDidChange.event;

	private _count: number | undefined;
	private _reading = false;
	private _readAt: number | undefined;
	private _isDisposed = false;

	constructor(
		private readonly _read: () => Promise<number>,
		private readonly _openInbox: () => void,
		private readonly _now: () => number = Date.now,
	) {
		super();
	}

	/** The number waiting, or `undefined` when it is unknown. */
	get count(): number | undefined {
		return this._count;
	}

	refresh(): void {
		const now = this._now();
		if (this._reading || this._isDisposed || this._readAt !== undefined && now - this._readAt < minReadIntervalMs) {
			return;
		}
		this._reading = true;
		this._readAt = now;
		this._read().then(count => count, () => undefined).then(count => {
			this._reading = false;
			const value = typeof count === 'number' && Number.isFinite(count) && count >= 0 ? Math.floor(count) : undefined;
			if (!this._isDisposed && value !== this._count) {
				this._count = value;
				this._onDidChange.fire();
			}
		});
	}

	/** The entry for the chat: nothing at zero or when the count is unknown. */
	describe(): IChatSessionHistoryStatus | undefined {
		const count = this._count;
		if (!count) {
			return undefined;
		}
		return {
			kind: 'live',
			message: count === 1
				? localize('cloudProjects.chat.needsYou.one', "Needs you: 1 item is waiting in this project's Inbox.")
				: localize('cloudProjects.chat.needsYou.many', "Needs you: {0} items are waiting in this project's Inbox.", count),
			action: { label: localize('cloudProjects.chat.needsYou.open', "Open Inbox"), run: async () => this._openInbox() },
		};
	}

	override dispose(): void {
		this._isDisposed = true;
		super.dispose();
	}
}
