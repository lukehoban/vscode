/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { asRecord, asRepositoryId, asString } from './cloudProjects.js';
import { parseCloudProjectsList, sanitizeCloudProjectsText, sanitizeGitHubUrl } from './cloudProjectsDataModels.js';

const maxTitleLength = 500;

function title(value: unknown): string | undefined {
	const raw = typeof value === 'number' ? String(value) : asString(value);
	return raw === undefined ? undefined : sanitizeCloudProjectsText(raw, maxTitleLength);
}

function num(value: unknown): number | undefined {
	return typeof value === 'number' && Number.isFinite(value) ? value : undefined;
}

/** How a worker session is presented. Statuses are an open set, so anything unknown is `Other` and shown neutrally. */
export const enum CloudProjectWorkerStatus {
	Starting = 'starting',
	Running = 'running',
	WaitingForAnswer = 'waitingForAnswer',
	Completed = 'completed',
	Failed = 'failed',
	Stopped = 'stopped',
	Idle = 'idle',
	Other = 'other',
}

export function getCloudProjectWorkerStatus(status: string | undefined, state?: string | undefined): CloudProjectWorkerStatus {
	switch (status ?? state) {
		case 'setting_up':
		case 'queued':
		case 'provisioning':
		case 'connecting':
		case 'starting':
		case 'reconnecting':
			return CloudProjectWorkerStatus.Starting;
		case 'working':
		case 'running':
			return CloudProjectWorkerStatus.Running;
		case 'needs_answer':
		case 'waiting_input':
			return CloudProjectWorkerStatus.WaitingForAnswer;
		case 'completed':
			return CloudProjectWorkerStatus.Completed;
		case 'failed':
			return CloudProjectWorkerStatus.Failed;
		case 'stopped':
			return CloudProjectWorkerStatus.Stopped;
		case 'idle':
		case 'ready':
		case 'disconnected':
		case 'ended':
			return CloudProjectWorkerStatus.Idle;
		default:
			return CloudProjectWorkerStatus.Other;
	}
}

/** The label of a status. An unknown value is shown as the service sent it (already sanitized), never as an error. */
export function describeCloudProjectWorkerStatus(status: string | undefined, state?: string | undefined): string {
	switch (getCloudProjectWorkerStatus(status, state)) {
		case CloudProjectWorkerStatus.Starting: return localize('cloudProjects.worker.starting', "Starting");
		case CloudProjectWorkerStatus.Running: return localize('cloudProjects.worker.running', "Running");
		case CloudProjectWorkerStatus.WaitingForAnswer: return localize('cloudProjects.worker.waiting', "Waiting for an answer");
		case CloudProjectWorkerStatus.Completed: return localize('cloudProjects.worker.completed', "Completed");
		case CloudProjectWorkerStatus.Failed: return localize('cloudProjects.worker.failed', "Failed");
		case CloudProjectWorkerStatus.Stopped: return localize('cloudProjects.worker.stopped', "Stopped");
		case CloudProjectWorkerStatus.Idle: return localize('cloudProjects.worker.idle', "Idle");
		default: return status ?? state ?? localize('cloudProjects.worker.unknown', "Unknown");
	}
}

/** The item a worker is working on. `number` is a string in the service responses. */
export interface ICloudProjectActivityItem {
	readonly kind?: string;
	readonly number?: string;
	readonly title?: string;
	readonly state?: string;
}

export interface ICloudProjectActivityLink {
	readonly url: string;
	readonly title?: string;
}

/** One worker session in the activity of a project. Names are read leniently. */
export interface ICloudProjectActivitySession {
	readonly sessionId: string;
	readonly title: string;
	readonly status?: string;
	readonly state?: string;
	readonly repositoryFullName?: string;
	/** Sessions report the repository by identifier; its name is looked up among the project's repositories. */
	readonly repositoryId?: string;
	readonly step?: { readonly label?: string; readonly done?: number; readonly total?: number };
	readonly groupName?: string;
	readonly groupKind?: string;
	readonly item?: ICloudProjectActivityItem;
	/** Only GitHub links survive parsing. */
	readonly linkedItems: readonly ICloudProjectActivityLink[];
	readonly lastActivityAt?: string;
	readonly startedAt?: string;
	readonly latestRun?: { readonly id?: string; readonly state?: string; readonly outcome?: string; readonly origin?: string; readonly trigger?: string };
	readonly error?: string;
	readonly archived: boolean;
}

/** The activity of a project. `partial` means the list is incomplete. */
export interface ICloudProjectActivity {
	readonly observedAt?: string;
	readonly partial: boolean;
	readonly nextCursor?: string;
	readonly sessions: readonly ICloudProjectActivitySession[];
	/** How many sessions are queued and not yet started. */
	readonly queued: number;
}

function parseItem(value: unknown): ICloudProjectActivityItem | undefined {
	const record = asRecord(value);
	return record ? { kind: title(record.kind), number: title(record.number), title: title(record.title), state: title(record.state) } : undefined;
}

export function parseCloudProjectActivitySession(value: unknown): ICloudProjectActivitySession | undefined {
	const record = asRecord(value);
	// The session id is used to open the session, so it is kept as it is.
	const sessionId = asString(record?.sessionId);
	if (!record || !sessionId) {
		return undefined;
	}
	const step = asRecord(record.step);
	const run = asRecord(record.latestRun);
	return {
		sessionId,
		title: title(record.title) ?? '',
		status: title(record.status),
		state: title(record.state),
		repositoryFullName: title(record.repositoryFullName),
		repositoryId: asRepositoryId(record.repositoryId),
		step: step ? { label: title(step.label), done: num(step.done), total: num(step.total) } : undefined,
		groupName: title(asRecord(record.group)?.name),
		groupKind: title(asRecord(record.group)?.kind),
		item: parseItem(record.item),
		linkedItems: parseCloudProjectsList(record.linkedItems, [], entry => {
			const link = asRecord(entry);
			const url = sanitizeGitHubUrl(link?.url ?? entry);
			return url ? { url, title: title(link?.title) } : undefined;
		}),
		lastActivityAt: title(record.lastActivityAt),
		startedAt: title(record.startedAt),
		latestRun: run ? { id: title(run.id), state: title(run.state), outcome: title(run.outcome), origin: title(run.origin), trigger: title(run.trigger) } : undefined,
		error: record.error ? title(asRecord(record.error)?.message ?? record.error) : undefined,
		archived: record.archived === true,
	};
}

export function parseCloudProjectActivity(value: unknown): ICloudProjectActivity {
	const record = asRecord(value);
	return {
		observedAt: title(record?.observedAt),
		partial: record?.partial === true,
		nextCursor: asString(record?.nextCursor) || undefined,
		sessions: parseCloudProjectsList(record?.sessions, [], parseCloudProjectActivitySession),
		queued: Array.isArray(record?.queued) ? record.queued.length : 0,
	};
}

/** Merges a further page into the sessions already read, keeping the first occurrence of each session. */
export function mergeCloudProjectActivity(current: ICloudProjectActivity | undefined, next: ICloudProjectActivity): ICloudProjectActivity {
	if (!current) {
		return next;
	}
	const known = new Set(current.sessions.map(session => session.sessionId));
	return { ...next, sessions: [...current.sessions, ...next.sessions.filter(session => !known.has(session.sessionId))] };
}

/** Sessions that need attention come first, then those running, then the rest in the order the service gave. */
export function sortCloudProjectActivity(sessions: readonly ICloudProjectActivitySession[]): readonly ICloudProjectActivitySession[] {
	const rank = (session: ICloudProjectActivitySession) => {
		switch (getCloudProjectWorkerStatus(session.status, session.state)) {
			case CloudProjectWorkerStatus.WaitingForAnswer: return 0;
			case CloudProjectWorkerStatus.Running: return 1;
			case CloudProjectWorkerStatus.Starting: return 2;
			default: return 3;
		}
	};
	return sessions.map((session, index) => ({ session, index })).sort((a, b) => rank(a.session) - rank(b.session) || a.index - b.index).map(entry => entry.session);
}

/** What helps to name a worker whose activity has no name of its own. */
export interface ICloudProjectActivityNames {
	readonly repositories: readonly { readonly repositoryId: string; readonly fullName: string }[];
	/** The titles the project's worker list gives, by session. */
	readonly workerTitles?: ReadonlyMap<string, string>;
}

/** Whether a title only repeats the session's repository, which is how the service reports a worker that has no name. */
export function isCloudProjectRepositoryTitle(title: string, session: Pick<ICloudProjectActivitySession, 'repositoryFullName' | 'repositoryId'>, repositories: ICloudProjectActivityNames['repositories']): boolean {
	const normalized = title.trim().toLowerCase();
	const own = getCloudProjectSessionRepositoryName(session, repositories);
	return (own !== undefined ? [own] : repositories.map(repository => repository.fullName)).some(fullName => {
		const name = fullName.toLowerCase();
		return normalized === name || normalized === name.slice(name.lastIndexOf('/') + 1);
	});
}

/** A label for a session: its name, or what it works on when it has none. Never the repository, which the row says apart. */
export function getCloudProjectActivityLabel(session: ICloudProjectActivitySession, names: ICloudProjectActivityNames = { repositories: [] }): string {
	const named = [session.title, names.workerTitles?.get(session.sessionId)].find(title => !!title && !isCloudProjectRepositoryTitle(title, session, names.repositories));
	return named
		|| session.item?.title
		|| session.linkedItems.find(link => !!link.title)?.title
		|| (session.groupName && /automation/iu.test(session.groupKind ?? '') ? getCloudProjectAutomationName(session.groupName) : undefined)
		|| localize('cloudProjects.activity.unnamedWorker', "Unnamed worker");
}

/**
 * The name of an automation as shown. The inbox agent is described by what it does, and a leading "Factory " is dropped
 * with the next letter capitalized.
 */
export function getCloudProjectAutomationName(name: string): string {
	if (/^inbox agent(?: · [0-9a-f]{8})?$/iu.test(name.trim())) {
		return localize('cloudProjects.activity.inboxAgent', "Sorts what needs you");
	}
	const match = /^factory\s+(?<first>\S)(?<rest>.*)$/isu.exec(name.trim());
	return match?.groups ? `${match.groups.first.toUpperCase()}${match.groups.rest}` : name;
}

/** Events that only record a setup step are not shown in the activity. */
export function isHiddenCloudProjectActivity(session: ICloudProjectActivitySession): boolean {
	const hidden = /repository[_\s-]?selection|session[_\s-]?created/iu;
	return hidden.test(session.groupKind ?? '') || hidden.test(session.item?.kind ?? '') || hidden.test(session.latestRun?.trigger ?? '');
}

/**
 * What a session did, in words, from the fields the response has: the state of its item, then the outcome of its latest run.
 * `undefined` means no field says more than the status, so the status label stays.
 */
export function getCloudProjectActivityOutcome(session: ICloudProjectActivitySession, openedBySession = false): string | undefined {
	const itemState = session.item?.state?.toLowerCase().replace(/[\s-]+/gu, '_');
	const isPullRequest = /pull/iu.test(session.item?.kind ?? '');
	switch (itemState) {
		case 'merged': return localize('cloudProjects.activity.merged', "Merged");
		// An open item may have been opened by somebody else, so "Opened" needs a sign that this session did it.
		case 'open': case 'opened': return openedBySession ? localize('cloudProjects.activity.opened', "Opened") : undefined;
		case 'not_planned': case 'closed_as_not_planned': return localize('cloudProjects.activity.notPlanned', "Closed as not planned");
		case 'closed': return isPullRequest ? localize('cloudProjects.activity.closedWithoutMerging', "Closed without merging") : localize('cloudProjects.activity.closed', "Closed");
	}
	if (/review|comment/iu.test(session.latestRun?.trigger ?? '')) {
		return localize('cloudProjects.activity.respondedToReview', "Responded to review");
	}
	if (session.latestRun?.outcome?.toLowerCase() === 'skipped') {
		return localize('cloudProjects.activity.skipped', "Skipped");
	}
	return undefined;
}

/** One line of the activity: a session, or the finished runs of one automation folded into a line. */
export interface ICloudProjectActivityRow {
	readonly key: string;
	readonly session?: ICloudProjectActivitySession;
	/** The text before the details, such as "Merged" or "Completed". */
	readonly detail: string;
	readonly title: string;
	readonly runs?: number;
}

function hasNothingToShow(session: ICloudProjectActivitySession, openedBySession: boolean): boolean {
	return getCloudProjectWorkerStatus(session.status, session.state) === CloudProjectWorkerStatus.Completed && !session.item && session.linkedItems.length === 0 && !session.error && getCloudProjectActivityOutcome(session, openedBySession) === undefined;
}

/**
 * The rows of the activity. `openedBySessionIds` are the sessions an output shows opened their item. Finished runs of an automation with nothing to show become one row per automation, such as
 * "Completed · name · 3 runs"; the others are one row per session. Hidden events are dropped.
 */
export function getCloudProjectActivityRows(sessions: readonly ICloudProjectActivitySession[], openedBySessionIds: ReadonlySet<string> = new Set(), names?: ICloudProjectActivityNames): readonly ICloudProjectActivityRow[] {
	const rows: ICloudProjectActivityRow[] = [];
	const folded = new Map<string, { row: ICloudProjectActivityRow; runs: number }>();
	for (const session of sortCloudProjectActivity(sessions)) {
		if (session.archived || isHiddenCloudProjectActivity(session)) {
			continue;
		}
		const automation = session.groupName && /automation/iu.test(session.groupKind ?? '') ? getCloudProjectAutomationName(session.groupName) : undefined;
		const opened = openedBySessionIds.has(session.sessionId);
		if (automation && hasNothingToShow(session, opened)) {
			const existing = folded.get(automation);
			if (existing) {
				existing.runs++;
				continue;
			}
			const entry = { row: { key: `automation:${automation}`, detail: describeCloudProjectWorkerStatus(session.status, session.state), title: automation, runs: 1 }, runs: 1 };
			folded.set(automation, entry);
			rows.push(entry.row);
			continue;
		}
		const outcome = getCloudProjectActivityOutcome(session, opened);
		const status = describeCloudProjectWorkerStatus(session.status, session.state);
		const number = session.item?.number ? `#${session.item.number}` : undefined;
		const isRunning = [CloudProjectWorkerStatus.Running, CloudProjectWorkerStatus.Starting, CloudProjectWorkerStatus.WaitingForAnswer].includes(getCloudProjectWorkerStatus(session.status, session.state));
		const detail = outcome && !isRunning ? [outcome, number].filter(Boolean).join(' · ') : [status, number].filter(Boolean).join(' · ');
		rows.push({ key: `session:${session.sessionId}`, session, detail: outcome === localize('cloudProjects.activity.skipped', "Skipped") && automation ? `${outcome} · ${automation}` : detail, title: getCloudProjectActivityLabel(session, names) });
	}
	return rows.map(row => {
		const entry = row.session ? undefined : folded.get(row.title);
		return entry ? { ...row, runs: entry.runs, detail: entry.runs === 1 ? `${row.detail} · ${row.title}` : `${row.detail} · ${row.title} · ${localize('cloudProjects.activity.runs', "{0} runs", entry.runs)}` } : row;
	});
}

/** The repository name of a session: the one it reports, or the name of its repository among the project's. */
export function getCloudProjectSessionRepositoryName(session: Pick<ICloudProjectActivitySession, 'repositoryFullName' | 'repositoryId'>, repositories: readonly { readonly repositoryId: string; readonly fullName: string }[]): string | undefined {
	return session.repositoryFullName ?? (session.repositoryId === undefined ? undefined : repositories.find(repository => repository.repositoryId === session.repositoryId)?.fullName);
}
