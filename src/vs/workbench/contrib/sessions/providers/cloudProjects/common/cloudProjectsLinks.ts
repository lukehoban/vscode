/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import type { ICloudProject } from './cloudProjects.js';
import type { ICloudProjectsWorkersScope } from './cloudProjectsDataClient.js';
import type { ICloudProjectsWorkerList } from './cloudProjectsDataModels.js';
import type { CloudProjectsViewState } from './cloudProjectsModel.js';

/** The authority of every Cloud Projects link: `{product scheme}://cloud-projects/...`. */
export const CLOUD_PROJECTS_LINK_AUTHORITY = 'cloud-projects';

/** The panes of a project a link can name. */
export const CLOUD_PROJECTS_LINK_TABS = ['inbox', 'workers', 'overview', 'library', 'automations', 'settings'] as const;
export type CloudProjectsLinkTab = typeof CLOUD_PROJECTS_LINK_TABS[number];

const MAX_ID_LENGTH = 128;
const ID_PATTERN = /^[A-Za-z0-9][A-Za-z0-9._-]*$/;
const MAX_PROJECTS_SEARCHED = 50;
const SEARCH_CONCURRENCY = 4;

/** The part of a URI a link is read from. */
export interface ICloudProjectsLinkParts {
	readonly scheme: string;
	readonly authority: string;
	readonly path: string;
	readonly query: string;
}

/** What a link names. Only identifiers are ever carried, never names or credentials. */
export type CloudProjectsLink =
	| { readonly kind: 'list' }
	| { readonly kind: 'project'; readonly projectId: string; readonly tab?: CloudProjectsLinkTab }
	| { readonly kind: 'session'; readonly sessionId: string; readonly projectId?: string };

function isValidId(value: string): boolean {
	return value.length > 0 && value.length <= MAX_ID_LENGTH && ID_PATTERN.test(value);
}

/**
 * Reads a Cloud Projects link. Returns `undefined` when the URI is not addressed to Cloud Projects at all,
 * `'invalid'` when it is but has a shape that is not accepted, and the parsed link otherwise.
 * Accepted: `/`, `/projects/{id}[?tab=…]`, `/projects/{id}/sessions/{id}` and `/sessions/{id}`. An unknown tab is ignored.
 */
export function parseCloudProjectsLink(parts: ICloudProjectsLinkParts, scheme: string): CloudProjectsLink | 'invalid' | undefined {
	if (parts.authority !== CLOUD_PROJECTS_LINK_AUTHORITY) {
		return undefined;
	}
	if (!scheme || parts.scheme !== scheme) {
		return 'invalid';
	}
	if (parts.path.includes('\\') || parts.path.includes('%')) {
		return 'invalid';
	}
	const segments = parts.path.split('/').filter((segment, index, all) => !(segment === '' && (index === 0 || index === all.length - 1)));
	if (segments.some(segment => segment === '')) {
		return 'invalid';
	}
	const params = new URLSearchParams(parts.query);
	const tabs = params.getAll('tab');
	if (tabs.length > 1) {
		return 'invalid';
	}
	const tab = CLOUD_PROJECTS_LINK_TABS.find(candidate => candidate === tabs[0]);

	if (segments.length === 0) {
		return { kind: 'list' };
	}
	if (segments[0] === 'projects' && segments.length === 2 && isValidId(segments[1])) {
		return { kind: 'project', projectId: segments[1], tab };
	}
	if (segments[0] === 'projects' && segments.length === 4 && segments[2] === 'sessions' && isValidId(segments[1]) && isValidId(segments[3])) {
		return { kind: 'session', projectId: segments[1], sessionId: segments[3] };
	}
	if (segments[0] === 'sessions' && segments.length === 2 && isValidId(segments[1])) {
		return { kind: 'session', sessionId: segments[1] };
	}
	return 'invalid';
}

/** The link that opens a project, optionally on one of its panes. */
export function createCloudProjectsLink(scheme: string, projectId: string, tab?: CloudProjectsLinkTab): string {
	const query = tab ? `?tab=${tab}` : '';
	return `${scheme}://${CLOUD_PROJECTS_LINK_AUTHORITY}/projects/${encodeURIComponent(projectId)}${query}`;
}

export type CloudProjectsLinkOutcome =
	| { readonly kind: 'disabled' }
	| { readonly kind: 'invalid' }
	/** The projects could not be read, so nothing can be said about whether the project exists. */
	| { readonly kind: 'unavailable'; readonly reason: 'signedOut' | 'reauthorize' | 'notAuthorized' | 'failed' }
	| { readonly kind: 'notFound' }
	| { readonly kind: 'list' }
	/** Opens one of the project's panes, or its shared view when the project is shared with the person. */
	| { readonly kind: 'project'; readonly project: ICloudProject; readonly shared: boolean; readonly tab: CloudProjectsLinkTab }
	| { readonly kind: 'session'; readonly project: ICloudProject; readonly sessionId: string; readonly title?: string };

export interface ICloudProjectsLinkContext {
	readonly enabled: boolean;
	readonly model: {
		readonly state: CloudProjectsViewState;
		refresh(options?: { readonly afterCurrent?: boolean }): Promise<void>;
	};
	listWorkers(scope: ICloudProjectsWorkersScope): Promise<ICloudProjectsWorkerList>;
}

type ReadyState = Extract<CloudProjectsViewState, { readonly kind: 'ready' }>;

/** Reads the loaded list, loading it first when it is not there yet. A failed read is reported as such, never as "not found". */
async function readProjects(context: ICloudProjectsLinkContext, forceReload: boolean): Promise<ReadyState | CloudProjectsLinkOutcome> {
	if (forceReload || context.model.state.kind === 'loading') {
		await context.model.refresh({ afterCurrent: true });
	}
	const state = context.model.state;
	switch (state.kind) {
		case 'ready':
			return state;
		case 'signedOut':
		case 'reauthorize':
		case 'notAuthorized':
			return { kind: 'unavailable', reason: state.kind };
		default:
			return { kind: 'unavailable', reason: 'failed' };
	}
}

function isOutcome(value: ReadyState | CloudProjectsLinkOutcome): value is CloudProjectsLinkOutcome {
	return value.kind !== 'ready';
}

function ownProjects(state: ReadyState): readonly ICloudProject[] {
	return state.projects.filter(project => project.orchestrator !== true);
}

async function findSession(context: ICloudProjectsLinkContext, projects: readonly ICloudProject[], sessionId: string): Promise<CloudProjectsLinkOutcome> {
	let failed = false;
	const queue = projects.slice(0, MAX_PROJECTS_SEARCHED);
	let found: CloudProjectsLinkOutcome | undefined;
	let next = 0;
	const worker = async () => {
		while (!found && next < queue.length) {
			const project = queue[next++];
			try {
				const list = await context.listWorkers({ projectId: project.projectId, coordinatorSessionId: project.coordinator?.sessionId, view: 'active' });
				const match = list.workers.find(candidate => candidate.sessionId === sessionId);
				if (match) {
					found = { kind: 'session', project, sessionId, title: match.title };
				} else if (!list.complete) {
					failed = true;
				}
			} catch {
				failed = true;
			}
		}
	};
	await Promise.all(Array.from({ length: Math.min(SEARCH_CONCURRENCY, queue.length) }, worker));
	if (found) {
		return found;
	}
	return failed || projects.length > MAX_PROJECTS_SEARCHED ? { kind: 'unavailable', reason: 'failed' } : { kind: 'notFound' };
}

/**
 * Decides what a link opens. This only reads: it never sends, creates or changes anything, and it
 * never reads a conversation, so a link cannot wake a sandbox.
 */
export async function resolveCloudProjectsLink(link: CloudProjectsLink | 'invalid', context: ICloudProjectsLinkContext): Promise<CloudProjectsLinkOutcome> {
	if (!context.enabled) {
		return { kind: 'disabled' };
	}
	if (link === 'invalid') {
		return { kind: 'invalid' };
	}
	if (link.kind === 'list') {
		return { kind: 'list' };
	}

	const resolve = async (state: ReadyState): Promise<CloudProjectsLinkOutcome> => {
		if (link.kind === 'project') {
			const own = ownProjects(state).find(project => project.projectId === link.projectId);
			if (own) {
				return { kind: 'project', project: own, shared: false, tab: link.tab ?? 'overview' };
			}
			const shared = state.shared.find(project => project.projectId === link.projectId);
			if (shared) {
				return { kind: 'project', project: shared, shared: true, tab: 'overview' };
			}
			// Without the shared list the project may be one of those, so it cannot be called missing.
			return state.sharedUnavailable ? { kind: 'unavailable', reason: 'failed' } : { kind: 'notFound' };
		}
		if (link.projectId !== undefined) {
			const project = ownProjects(state).find(candidate => candidate.projectId === link.projectId);
			return project ? findSession(context, [project], link.sessionId) : { kind: 'notFound' };
		}
		return findSession(context, ownProjects(state), link.sessionId);
	};

	let read = await readProjects(context, false);
	if (isOutcome(read)) {
		return read;
	}
	let outcome = await resolve(read);
	if (outcome.kind === 'notFound') {
		// The list may be older than the link, so read it again once before saying the project is not there.
		read = await readProjects(context, true);
		if (isOutcome(read)) {
			return read;
		}
		outcome = await resolve(read);
	}
	return outcome;
}
