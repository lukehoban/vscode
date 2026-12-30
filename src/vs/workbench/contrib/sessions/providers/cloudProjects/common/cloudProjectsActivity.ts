/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { asRecord, asString } from './cloudProjects.js';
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
	readonly step?: { readonly label?: string; readonly done?: number; readonly total?: number };
	readonly groupName?: string;
	readonly item?: ICloudProjectActivityItem;
	/** Only GitHub links survive parsing. */
	readonly linkedItems: readonly ICloudProjectActivityLink[];
	readonly lastActivityAt?: string;
	readonly startedAt?: string;
	readonly latestRun?: { readonly id?: string; readonly state?: string; readonly outcome?: string };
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
		step: step ? { label: title(step.label), done: num(step.done), total: num(step.total) } : undefined,
		groupName: title(asRecord(record.group)?.name),
		item: parseItem(record.item),
		linkedItems: parseCloudProjectsList(record.linkedItems, [], entry => {
			const link = asRecord(entry);
			const url = sanitizeGitHubUrl(link?.url ?? entry);
			return url ? { url, title: title(link?.title) } : undefined;
		}),
		lastActivityAt: title(record.lastActivityAt),
		startedAt: title(record.startedAt),
		latestRun: run ? { id: title(run.id), state: title(run.state), outcome: title(run.outcome) } : undefined,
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

/** A label for a session, falling back to its item or status when it has no title. */
export function getCloudProjectActivityLabel(session: ICloudProjectActivitySession): string {
	return session.title || session.item?.title || describeCloudProjectWorkerStatus(session.status, session.state);
}
