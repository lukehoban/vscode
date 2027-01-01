/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { getCloudProjectSessionRepositoryName, ICloudProjectActivitySession } from './cloudProjectsActivity.js';
import { ICloudProject } from './cloudProjects.js';
import { ICloudProjectsInboxSummary, sanitizeGitHubUrl } from './cloudProjectsDataModels.js';
import { getCloudProjectLinkLabel, getCloudProjectRepositoryFromUrl, ICloudProjectOutput } from './cloudProjectsOverviewTypes.js';

/** One project that has items waiting, across all of the person's projects. */
export interface ICloudProjectNeedsAttentionRow {
	readonly project: ICloudProject;
	readonly open: number;
	readonly snoozed: number;
	readonly wakeAt?: string;
}

/**
 * The projects with open inbox items, most waiting first. A project the service counts but the list does not
 * know, and an orchestrator project, is left out; the number left out is returned so a total is never final.
 */
export function buildCloudProjectsNeedsAttention(summary: ICloudProjectsInboxSummary, projects: readonly ICloudProject[]): { readonly rows: readonly ICloudProjectNeedsAttentionRow[]; readonly unknownProjects: number } {
	const known = new Map(projects.filter(project => !project.orchestrator).map(project => [project.projectId, project]));
	const rows: ICloudProjectNeedsAttentionRow[] = [];
	let unknownProjects = 0;
	for (const entry of summary.projects) {
		const project = known.get(entry.projectId);
		if (!project) {
			if (entry.open > 0 && !projects.some(candidate => candidate.projectId === entry.projectId)) {
				unknownProjects++;
			}
			continue;
		}
		if (entry.open > 0) {
			rows.push({ project, open: entry.open, snoozed: entry.snoozed, wakeAt: entry.wakeAt });
		}
	}
	rows.sort((a, b) => b.open - a.open || a.project.name.localeCompare(b.project.name));
	return { rows, unknownProjects };
}

/** The notice for a list that is not the whole list, so a count of it is never presented as final. */
export function getCloudProjectsPartialNotice(state: { readonly hasMore: boolean; readonly failed?: boolean }): string | undefined {
	if (state.failed) {
		return localize('cloudProjects.partial.failed', "Part of this list could not be loaded, so it may be incomplete and counts are not final.");
	}
	return state.hasMore ? localize('cloudProjects.partial.more', "Only part of this list is loaded, so counts are not final. Load More to see the rest.") : undefined;
}

export interface ICloudProjectOpenPullRequest {
	readonly url: string;
	readonly label: string;
	readonly lastAction?: string;
	readonly createdAt?: string;
	/** The title the output gave, when it had one. */
	readonly title?: string;
	readonly repository?: string;
	readonly number?: number;
}

/** The pull requests whose session the activity shows as merged, by address. */
export function getCloudProjectMergedPullRequests(sessions: readonly ICloudProjectActivitySession[], repositories: readonly { readonly repositoryId: string; readonly fullName: string }[]): ReadonlySet<string> {
	const merged = new Set<string>();
	for (const session of sessions) {
		const repository = getCloudProjectSessionRepositoryName(session, repositories);
		if (repository && session.item?.number && /pull/iu.test(session.item.kind ?? '') && /^merged$/iu.test(session.item.state ?? '')) {
			merged.add(`https://github.com/${repository}/pull/${session.item.number}`.toLowerCase());
		}
	}
	return merged;
}

const pullRequestPath = /^\/[^/]+\/[^/]+\/pull\/\d+$/u;

function time(value: string | undefined): number | undefined {
	const parsed = value ? Date.parse(value) : NaN;
	return Number.isNaN(parsed) ? undefined : parsed;
}

/** Whether a later listed output replaces the current one: a dated one beats an undated one and a tie keeps the earlier listed. */
function isNewer(candidate: number | undefined, current: number | undefined): boolean {
	return candidate !== undefined && (current === undefined || candidate > current);
}

/**
 * The pull requests the outputs name that the outputs don't say were merged or closed, so they may be open. The outputs are listed newest
 * first, so on a tie or a missing time the output listed first wins; a dated output always beats an undated one.
 * Only https GitHub pull request links count, and a trailing slash or different letter case is the same pull
 * request. The outputs read so far may be only part of the whole.
 */
export function getCloudProjectOpenPullRequests(outputs: readonly ICloudProjectOutput[]): readonly ICloudProjectOpenPullRequest[] {
	const latest = new Map<string, { time: number | undefined; action: string | undefined; createdAt: string | undefined; title: string | undefined }>();
	for (const output of outputs) {
		for (const link of output.links) {
			const sanitized = sanitizeGitHubUrl(link.url);
			const path = sanitized ? new URL(sanitized).pathname.toLowerCase().replace(/\/+$/u, '') : undefined;
			if (!path || !pullRequestPath.test(path)) {
				continue;
			}
			const url = `https://github.com${path}`;
			const at = time(output.createdAt);
			const current = latest.get(url);
			if (!current || isNewer(at, current.time)) {
				latest.set(url, { time: at, action: output.action, createdAt: output.createdAt, title: link.title ?? current?.title });
			}
		}
	}
	return [...latest.entries()]
		.filter(([, value]) => !/^(?:merged|closed)$/iu.test(value.action ?? ''))
		.sort((a, b) => (b[1].time ?? 0) - (a[1].time ?? 0))
		.map(([url, value]) => ({ url, label: getCloudProjectLinkLabel(url, value.title), title: value.title, repository: getCloudProjectRepositoryFromUrl(url), number: Number(/\/(?<number>\d+)$/u.exec(url)?.groups?.number) || undefined, lastAction: value.action, createdAt: value.createdAt }));
}
