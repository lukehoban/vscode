/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { hasKey } from '../../../../../../base/common/types.js';
import { localize } from '../../../../../../nls.js';
import { ICloudProjectsDataProvider } from './cloudProjectsDataClient.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { buildCloudProjectInboxAnswers, canReplyToCloudProjectInboxEntry, CloudProjectInboxAnswers, CloudProjectInboxQuestionInput, parseCloudProjectInboxEntryEnvelope, CloudProjectInboxResponse, getCloudProjectInboxResponses, ICloudProjectInboxEntry, ICloudProjectsInboxSummary, isValidCloudProjectSnoozeUntil, normalizeCloudProjectInboxReply, sanitizeGitHubUrl } from './cloudProjectsDataModels.js';
import { CloudProjectsViewModelBase, CloudProjectsWriteOutcome, toCloudProjectsWriteOutcome } from './cloudProjectsViewModelBase.js';

const maxOpenInboxPages = 10;

export type CloudProjectsInboxTab = 'open' | 'resolved' | 'snoozed';

export const CLOUD_PROJECTS_INBOX_TABS: readonly CloudProjectsInboxTab[] = ['open', 'resolved', 'snoozed'];

/** The inbox of one project: three tabs, answers, replies and snoozing, and the open-item count for badges. */
export class CloudProjectsInboxModel extends CloudProjectsViewModelBase {
	private _tab: CloudProjectsInboxTab = 'open';
	private _items: readonly ICloudProjectInboxEntry[] = [];
	private _openCount: number | undefined;
	private _nextCursor: string | undefined;
	private _version: string | undefined;
	private _wakeAt: number | undefined;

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
		return this._openCount ?? 0;
	}

	/** Whether the number of open items was read at least once. */
	get isOpenCountKnown(): boolean {
		return this._openCount !== undefined;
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
			let page = await this._provider.listInboxEntries(this.projectId, tab);
			let items = page.items;
			// Resolved and snoozed lists are a single page; the open list follows a bounded number of pages.
			for (let pages = 1; tab === 'open' && page.nextCursor && pages < maxOpenInboxPages; pages++) {
				page = await this._provider.listInboxEntries(this.projectId, tab, { cursor: page.nextCursor });
				items = [...items, ...page.items];
			}
			if (tab !== this._tab) {
				return;
			}
			this._items = items;
			this._nextCursor = tab === 'open' ? page.nextCursor : undefined;
		});
		await this.refreshBadge();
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

	/** Updates the badge from the inbox summary; failures leave the previous count. */
	async refreshBadge(): Promise<void> {
		try {
			this._applySummary(await this._provider.getInboxSummary());
			this._fire();
		} catch {
			// Keep the previous count.
		}
	}

	/** Re-reads the items only when the summary shows a new version or a snooze has ended, instead of on every poll. */
	async refreshIfChanged(now: number = Date.now()): Promise<boolean> {
		let summary: ICloudProjectsInboxSummary;
		try {
			summary = await this._provider.getInboxSummary();
		} catch {
			return false;
		}
		const previousVersion = this._version;
		const wakeAt = this._wakeAt;
		this._applySummary(summary);
		if (this._version !== previousVersion || (wakeAt !== undefined && wakeAt <= now)) {
			await this.refresh();
			return true;
		}
		this._fire();
		return false;
	}

	private _applySummary(summary: ICloudProjectsInboxSummary): void {
		const project = summary.projects.find(candidate => candidate.projectId === this.projectId);
		// Items being answered are no longer waiting for the user.
		const answering = this._tab === 'open' ? this._items.filter(item => item.answering !== undefined).length : 0;
		this._openCount = Math.max(0, (project?.open ?? 0) - answering);
		this._version = project?.version;
		const wakeAt = project?.wakeAt ? Date.parse(project.wakeAt) : NaN;
		this._wakeAt = Number.isFinite(wakeAt) ? wakeAt : undefined;
	}

	/**
	 * Answers an item. Tasks accept, decline or cancel; reviews only decline or cancel. A new attempt after a
	 * refusal, a release or a conflict uses a new identifier; an unknown outcome resends the same request.
	 */
	respond(item: Pick<ICloudProjectInboxEntry, 'itemId' | 'kind' | 'requestId'>, response: CloudProjectInboxResponse, options: { readonly answers?: CloudProjectInboxAnswers; readonly dontAskAgain?: boolean } = {}): Promise<CloudProjectsWriteOutcome> {
		if (!item.requestId || !getCloudProjectInboxResponses(item).includes(response)) {
			return Promise.resolve({ kind: 'failed', message: localize('cloudProjects.inbox.cannotRespond', "This item can't be answered that way.") });
		}
		const requestId = item.requestId;
		return this._write(`respond:${item.itemId}:${requestId}:${response}:${JSON.stringify(options)}`, async commandId => {
			const result = await this._provider.respondToInboxEntry(item.itemId, requestId, response, { ...options, commandId });
			return toSettledOutcome(result);
		});
	}

	/** Accepts an item with the user's input for every question; required questions must be answered. */
	answer(item: ICloudProjectInboxEntry, inputs: Readonly<Record<string, CloudProjectInboxQuestionInput>>, options: { readonly dontAskAgain?: boolean; readonly freeform?: Readonly<Record<string, string>> } = {}): Promise<CloudProjectsWriteOutcome> {
		if (!item.answerable) {
			return Promise.resolve({ kind: 'failed', message: localize('cloudProjects.inbox.unreadable', "This item can't be answered here.") });
		}
		const { answers, missing, invalid } = buildCloudProjectInboxAnswers(item.questions, inputs, options.freeform);
		if (invalid.length > 0) {
			return Promise.resolve({ kind: 'failed', message: localize('cloudProjects.inbox.outOfRange', "An answer is outside the allowed range or length.") });
		}
		if (missing.length > 0) {
			return Promise.resolve({ kind: 'failed', message: localize('cloudProjects.inbox.required', "Answer every required question first.") });
		}
		return this.respond(item, 'accept', { answers, dontAskAgain: options.dontAskAgain });
	}

	reply(item: Pick<ICloudProjectInboxEntry, 'itemId' | 'source' | 'sessionId'>, text: string): Promise<CloudProjectsWriteOutcome> {
		const normalized = normalizeCloudProjectInboxReply(text);
		if (!canReplyToCloudProjectInboxEntry(item) || normalized === undefined) {
			return Promise.resolve({ kind: 'failed', message: localize('cloudProjects.inbox.cannotReply', "A reply has 1-2,000 characters and isn't available for this item.") });
		}
		return this._write(`reply:${item.itemId}:${normalized}`, async commandId => {
			await this._provider.replyToInboxEntry(item.itemId, normalized, { commandId });
			return { kind: 'done' };
		});
	}

	/** Snoozes until the given time (within 30 days); `null` clears the snooze. */
	snooze(itemId: string, until: string | null): Promise<CloudProjectsWriteOutcome> {
		if (!isValidCloudProjectSnoozeUntil(until)) {
			return Promise.resolve({ kind: 'failed', message: localize('cloudProjects.inbox.invalidSnooze', "An item can be snoozed for up to 30 days.") });
		}
		return this._write(`snooze:${itemId}:${until}`, async commandId => {
			const result = await this._provider.snoozeInboxEntry(itemId, until, { commandId });
			return toSettledOutcome(result);
		});
	}

	/** Maps inbox refusals; a refusal can carry the current item, which replaces the stale one. */
	private _toOutcome(error: unknown): { readonly outcome: CloudProjectsWriteOutcome; readonly carriedItem: boolean } {
		let carriedItem = false;
		const outcome = this._mapRefusal(error, () => { carriedItem = true; });
		return { outcome, carriedItem };
	}

	private _mapRefusal(error: unknown, onCarriedItem: () => void): CloudProjectsWriteOutcome {
		if (error instanceof CloudProjectsApiError) {
			const latest = parseCloudProjectInboxEntryEnvelope(error.body);
			if (latest) {
				onCarriedItem();
				this._items = this._items.map(item => item.itemId === latest.itemId ? latest : item);
			}
			switch (error.code) {
				case 'inbox_item_resolved':
				case 'inbox_item_not_found':
					return { kind: 'alreadyResolved' };
				case 'inbox_request_stale':
					return { kind: 'stale' };
				case 'inbox_item_answering':
					return { kind: 'answering' };
				case 'inbox_reply_unsupported':
					return { kind: 'failed', message: localize('cloudProjects.inbox.replyUnsupported', "This item can't take a reply. Answer it instead.") };
				case 'inbox_snooze_full':
					return { kind: 'failed', message: localize('cloudProjects.inbox.snoozeFull', "100 items are snoozed. Bring one back first.") };
			}
		}
		return toCloudProjectsWriteOutcome(error);
	}

	private async _write(key: string, write: (commandId: string) => Promise<CloudProjectsWriteOutcome>): Promise<CloudProjectsWriteOutcome> {
		const result = await this._pendingWrites.run(key, write);
		const { outcome, carriedItem } = hasKey(result, { error: true }) ? this._toOutcome(result.error) : { outcome: result.value, carriedItem: false };
		// A stale refusal carries the latest item, which is kept as it is instead of being re-read.
		if (outcome.kind !== 'unknown' && !(outcome.kind === 'stale' && carriedItem)) {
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

function toSettledOutcome(result: { readonly settled: boolean; readonly released: boolean; readonly item?: ICloudProjectInboxEntry }): CloudProjectsWriteOutcome {
	if (result.released) {
		return { kind: 'released' };
	}
	const effect = result.item?.resolution?.effectStatus;
	if (effect === 'failed') {
		return { kind: 'failed', message: localize('cloudProjects.inbox.effectFailed', "Your answer was sent, but its action didn't apply.") };
	}
	if (effect === 'withdrawn') {
		return { kind: 'failed', message: localize('cloudProjects.inbox.effectWithdrawn', "Your answer wasn't used.") };
	}
	return result.settled ? { kind: 'done' } : { kind: 'pending' };
}
