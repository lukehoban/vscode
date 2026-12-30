/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { ICloudProjectsDataProvider } from './cloudProjectsDataClient.js';
import { ICloudProjectInboxEntry, sanitizeGitHubUrl } from './cloudProjectsDataModels.js';
import { CloudProjectsViewModelBase, CloudProjectsWriteOutcome, toCloudProjectsWriteOutcome } from './cloudProjectsViewModelBase.js';

export type CloudProjectsInboxTab = 'open' | 'resolved' | 'snoozed';

export const CLOUD_PROJECTS_INBOX_TABS: readonly CloudProjectsInboxTab[] = ['open', 'resolved', 'snoozed'];

/** The inbox of one project: three tabs, answers, replies and snoozing, and the open-item count for badges. */
export class CloudProjectsInboxModel extends CloudProjectsViewModelBase {
	private _tab: CloudProjectsInboxTab = 'open';
	private _items: readonly ICloudProjectInboxEntry[] = [];
	private _openCount = 0;
	private _nextCursor: string | undefined;

	constructor(
		private readonly _provider: ICloudProjectsDataProvider,
		readonly projectId: string,
	) {
		super();
	}

	get tab(): CloudProjectsInboxTab {
		return this._tab;
	}

	get items(): readonly ICloudProjectInboxEntry[] {
		return this._items;
	}

	/** The number of open items, for the badge in the project tree. */
	get openCount(): number {
		return this._openCount;
	}

	get hasMore(): boolean {
		return this._nextCursor !== undefined;
	}

	async setTab(tab: CloudProjectsInboxTab): Promise<void> {
		this._tab = tab;
		await this.refresh();
	}

	async refresh(): Promise<void> {
		const tab = this._tab;
		await this._load(async () => {
			const page = await this._provider.listInboxEntries(this.projectId, tab);
			if (tab !== this._tab) {
				return;
			}
			this._items = page.items;
			this._nextCursor = page.nextCursor;
			if (tab === 'open') {
				this._openCount = page.items.length;
			}
		});
		if (tab !== 'open') {
			await this.refreshBadge();
		}
	}

	async loadMore(): Promise<void> {
		const cursor = this._nextCursor;
		const tab = this._tab;
		if (!cursor) {
			return;
		}
		await this._load(async () => {
			const page = await this._provider.listInboxEntries(this.projectId, tab, { cursor });
			if (tab === this._tab) {
				this._items = [...this._items, ...page.items];
				this._nextCursor = page.nextCursor;
			}
		});
	}

	/** Updates only the badge count; failures leave the previous count. */
	async refreshBadge(): Promise<void> {
		try {
			this._openCount = (await this._provider.listInboxEntries(this.projectId, 'open')).items.length;
			this._fire();
		} catch {
			// Keep the previous count.
		}
	}

	respond(itemId: string, response: string): Promise<CloudProjectsWriteOutcome> {
		return this._write(`respond:${itemId}:${response}`, async commandId => {
			const result = await this._provider.respondToInboxEntry(itemId, response, { commandId });
			return result.released ? { kind: 'released' } : result.settled ? { kind: 'done' } : { kind: 'pending' };
		});
	}

	reply(itemId: string, text: string): Promise<CloudProjectsWriteOutcome> {
		return this._write(`reply:${itemId}:${text}`, async commandId => {
			await this._provider.replyToInboxEntry(itemId, text, { commandId });
			return { kind: 'done' };
		});
	}

	snooze(itemId: string, until: string): Promise<CloudProjectsWriteOutcome> {
		return this._write(`snooze:${itemId}:${until}`, async commandId => {
			const result = await this._provider.snoozeInboxEntry(itemId, until, { commandId });
			return result.released ? { kind: 'released' } : result.settled ? { kind: 'done' } : { kind: 'pending' };
		});
	}

	private async _write(key: string, write: (commandId: string) => Promise<CloudProjectsWriteOutcome>): Promise<CloudProjectsWriteOutcome> {
		const result = await this._pendingWrites.run(key, write);
		const outcome = 'error' in result ? toCloudProjectsWriteOutcome(result.error) : result.value;
		if (outcome.kind !== 'unknown') {
			await this.refresh();
		}
		return outcome;
	}
}

/**
 * Approve and merge only ever navigate to GitHub, so the user performs the
 * action there. Returns the URL to open, or undefined if it is not a GitHub URL.
 */
export function getCloudProjectsInboxActionUrl(action: { readonly url: string }): string | undefined {
	return sanitizeGitHubUrl(action.url);
}
