/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { ICloudProjectInboxEntry } from './cloudProjectsDataModels.js';

export type CloudProjectInboxGroupBy = 'type' | 'repository' | 'source' | 'none';
export type CloudProjectInboxSortBy = 'priority' | 'newest' | 'oldest';

export const CLOUD_PROJECT_INBOX_GROUPS: readonly CloudProjectInboxGroupBy[] = ['type', 'repository', 'source', 'none'];
export const CLOUD_PROJECT_INBOX_SORTS: readonly CloudProjectInboxSortBy[] = ['priority', 'newest', 'oldest'];

export interface ICloudProjectInboxSection {
	/** Stable for a group, so that the view can keep it expanded or collapsed. */
	readonly id: string;
	readonly label: string;
	readonly items: readonly ICloudProjectInboxEntry[];
}

export function describeCloudProjectInboxGroupBy(groupBy: CloudProjectInboxGroupBy): string {
	switch (groupBy) {
		case 'type': return localize('cloudProjects.inbox.groupBy.type', "Type");
		case 'repository': return localize('cloudProjects.inbox.groupBy.repository', "Repository");
		case 'source': return localize('cloudProjects.inbox.groupBy.source', "Source");
		case 'none': return localize('cloudProjects.inbox.groupBy.none', "None");
	}
}

export function describeCloudProjectInboxSortBy(sortBy: CloudProjectInboxSortBy): string {
	switch (sortBy) {
		case 'priority': return localize('cloudProjects.inbox.sortBy.priority', "Priority");
		case 'newest': return localize('cloudProjects.inbox.sortBy.newest', "Newest");
		case 'oldest': return localize('cloudProjects.inbox.sortBy.oldest', "Oldest");
	}
}

export function describeCloudProjectInboxKind(kind: string): string {
	switch (kind) {
		case 'question': return localize('cloudProjects.inbox.kind.question', "Question");
		case 'task': return localize('cloudProjects.inbox.kind.task', "Task");
		case 'review': return localize('cloudProjects.inbox.kind.review', "Review");
		default: return localize('cloudProjects.inbox.kind.other', "Other");
	}
}

/** The source is an open set; known values are named and any other value has no name. */
export function describeCloudProjectInboxSource(source: string | undefined): string | undefined {
	switch (source) {
		case 'session_request':
		case 'session_question':
		case 'session_review': return localize('cloudProjects.inbox.source.session', "Worker Request");
		case 'merge_approval': return localize('cloudProjects.inbox.source.merge', "Merge Approval");
		case 'needs_human':
		case 'needs_you_raised': return localize('cloudProjects.inbox.source.needsYou', "Needs You");
		case 'update_inbox': return localize('cloudProjects.inbox.source.update', "Update");
		case 'watch': return localize('cloudProjects.inbox.source.watch', "Watch");
		case 'inbox_ask': return localize('cloudProjects.inbox.source.ask', "Coordinator");
		default: return undefined;
	}
}

/** Questions that block work come before reviews, then tasks; anything else last. */
function getPriority(item: ICloudProjectInboxEntry): number {
	if (item.requestKind === 'permission') {
		return 0;
	}
	switch (item.kind) {
		case 'question': return 1;
		case 'review': return 2;
		case 'task': return 3;
		default: return 4;
	}
}

function getTime(value: string | undefined): number {
	const time = value ? Date.parse(value) : NaN;
	return Number.isNaN(time) ? 0 : time;
}

export function sortCloudProjectInboxItems(items: readonly ICloudProjectInboxEntry[], sortBy: CloudProjectInboxSortBy): ICloudProjectInboxEntry[] {
	const newestFirst = (a: ICloudProjectInboxEntry, b: ICloudProjectInboxEntry) => getTime(b.createdAt) - getTime(a.createdAt);
	switch (sortBy) {
		case 'oldest': return [...items].sort((a, b) => -newestFirst(a, b));
		case 'newest': return [...items].sort(newestFirst);
		case 'priority': return [...items].sort((a, b) => getPriority(a) - getPriority(b) || newestFirst(a, b));
	}
}

function getGroup(item: ICloudProjectInboxEntry, groupBy: CloudProjectInboxGroupBy): { readonly id: string; readonly label: string } {
	switch (groupBy) {
		case 'type': return { id: `type:${item.kind}`, label: describeCloudProjectInboxKind(item.kind) };
		case 'repository': return item.repository
			? { id: `repository:${item.repository}`, label: item.repository }
			: { id: 'repository:', label: localize('cloudProjects.inbox.noRepository', "No Repository") };
		case 'source': {
			const label = describeCloudProjectInboxSource(item.source);
			return { id: `source:${label ? item.source : ''}`, label: label ?? localize('cloudProjects.inbox.source.other', "Other Sources") };
		}
		case 'none': return { id: 'all', label: '' };
	}
}

/**
 * Groups and orders the items of the Open list. Snoozed items are always last, in a section called "Later",
 * whatever the grouping is.
 */
export function groupCloudProjectInboxItems(open: readonly ICloudProjectInboxEntry[], snoozed: readonly ICloudProjectInboxEntry[], groupBy: CloudProjectInboxGroupBy, sortBy: CloudProjectInboxSortBy): ICloudProjectInboxSection[] {
	const sections = new Map<string, { label: string; items: ICloudProjectInboxEntry[] }>();
	for (const item of sortCloudProjectInboxItems(open, sortBy)) {
		const group = getGroup(item, groupBy);
		const section = sections.get(group.id) ?? { label: group.label, items: [] };
		section.items.push(item);
		sections.set(group.id, section);
	}
	const result = [...sections].map(([id, section]) => ({ id, label: section.label, items: section.items }));
	if (snoozed.length > 0) {
		result.push({ id: 'later', label: localize('cloudProjects.inbox.later', "Later"), items: sortCloudProjectInboxItems(snoozed, sortBy) });
	}
	return result;
}

export interface ICloudProjectSnoozePreset {
	readonly id: 'hour' | 'later' | 'tomorrow' | 'monday';
	readonly label: string;
	readonly until: Date;
}

/** The snooze choices: in 1 hour, later today at 18:00, tomorrow at 09:00 and next Monday at 09:00. Later today is left out after 18:00. */
export function getCloudProjectSnoozePresets(now: Date): ICloudProjectSnoozePreset[] {
	const at = (daysFromNow: number, hour: number) => {
		const date = new Date(now.getFullYear(), now.getMonth(), now.getDate() + daysFromNow, hour, 0, 0, 0);
		return date;
	};
	const presets: ICloudProjectSnoozePreset[] = [
		{ id: 'hour', label: localize('cloudProjects.snooze.hour', "In 1 Hour"), until: new Date(now.getTime() + 60 * 60 * 1000) },
	];
	const evening = at(0, 18);
	if (evening.getTime() - now.getTime() > 60 * 60 * 1000) {
		presets.push({ id: 'later', label: localize('cloudProjects.snooze.later', "Later Today, 18:00"), until: evening });
	}
	presets.push({ id: 'tomorrow', label: localize('cloudProjects.snooze.tomorrow', "Tomorrow, 09:00"), until: at(1, 9) });
	// Always the Monday after today, never today.
	const daysUntilMonday = ((8 - now.getDay()) % 7) || 7;
	presets.push({ id: 'monday', label: localize('cloudProjects.snooze.monday', "Next Monday, 09:00"), until: at(daysUntilMonday, 9) });
	return presets;
}

/**
 * The ids of items that arrived since the last look. The first look only records what exists, so that
 * opening the inbox does not announce everything that was already waiting.
 */
export class CloudProjectInboxNewItemTracker {
	private _known: Set<string> | undefined;

	update(items: readonly Pick<ICloudProjectInboxEntry, 'itemId'>[]): string[] {
		const ids = items.map(item => item.itemId);
		const baseline = this._known === undefined;
		const fresh = baseline ? [] : ids.filter(id => !this._known!.has(id));
		this._known = new Set([...(this._known ?? []), ...ids]);
		return fresh;
	}
}
