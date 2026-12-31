/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { ICloudProjectSessionSummary } from './cloudProjectsDataModels.js';
import type { ICloudProjectsArchiveFinishedResult } from './cloudProjectsWorkersModel.js';

export const enum CloudProjectWorkerState {
	Starting = 'starting',
	Running = 'running',
	WaitingForAnswer = 'waitingForAnswer',
	NeedsSignIn = 'needsSignIn',
	Completed = 'completed',
	Failed = 'failed',
	Stopped = 'stopped',
	Idle = 'idle',
	Other = 'other',
}

/** A worker that has been quiet this long counts as ended. */
export const CLOUD_PROJECT_WORKER_ENDED_AFTER_MS = 60 * 60 * 1000;
/** A failure this old, or a failure followed by a completed one, is shown as older. */
export const CLOUD_PROJECT_WORKER_OLDER_AFTER_MS = 72 * 60 * 60 * 1000;

/** The status is an open set; anything unknown is shown as it is. */
export function getCloudProjectWorkerState(status: string | undefined): CloudProjectWorkerState {
	switch (status?.toLowerCase()) {
		case 'setting_up':
		case 'queued':
		case 'provisioning':
		case 'connecting':
		case 'starting':
		case 'reconnecting':
			return CloudProjectWorkerState.Starting;
		case 'working':
		case 'running':
			return CloudProjectWorkerState.Running;
		case 'needs_answer':
		case 'waiting_input':
		case 'waiting':
			return CloudProjectWorkerState.WaitingForAnswer;
		case 'auth_required':
			return CloudProjectWorkerState.NeedsSignIn;
		case 'completed':
			return CloudProjectWorkerState.Completed;
		case 'failed':
			return CloudProjectWorkerState.Failed;
		case 'stopped':
			return CloudProjectWorkerState.Stopped;
		case 'idle':
		case 'ready':
		case 'disconnected':
		case 'ended':
			return CloudProjectWorkerState.Idle;
		default:
			return CloudProjectWorkerState.Other;
	}
}

/**
 * A worker is finished only when it is known to be completed, failed, stopped or idle and has no active turn.
 * Running, starting, waiting, signing in and unrecognised workers are never finished.
 */
export function isCloudProjectWorkerFinished(worker: Pick<ICloudProjectSessionSummary, 'status' | 'activeTurnId'>): boolean {
	if (worker.activeTurnId !== undefined) {
		return false;
	}
	switch (getCloudProjectWorkerState(worker.status)) {
		case CloudProjectWorkerState.Completed:
		case CloudProjectWorkerState.Failed:
		case CloudProjectWorkerState.Stopped:
		case CloudProjectWorkerState.Idle:
			return true;
		default:
			return false;
	}
}

export function describeCloudProjectWorkerStatus(worker: Pick<ICloudProjectSessionSummary, 'status'>): string {
	switch (getCloudProjectWorkerState(worker.status)) {
		case CloudProjectWorkerState.Starting: return localize('cloudProjects.worker.status.starting', "Starting");
		case CloudProjectWorkerState.Running: return localize('cloudProjects.worker.status.running', "Running");
		case CloudProjectWorkerState.WaitingForAnswer: return localize('cloudProjects.worker.status.waiting', "Waiting for an Answer");
		case CloudProjectWorkerState.NeedsSignIn: return localize('cloudProjects.worker.status.signIn', "Needs Sign-in");
		case CloudProjectWorkerState.Completed: return localize('cloudProjects.worker.status.completed', "Completed");
		case CloudProjectWorkerState.Failed: return localize('cloudProjects.worker.status.failed', "Failed");
		case CloudProjectWorkerState.Stopped: return localize('cloudProjects.worker.status.stopped', "Stopped");
		case CloudProjectWorkerState.Idle: return localize('cloudProjects.worker.status.idle', "Idle");
		case CloudProjectWorkerState.Other: return worker.status ?? localize('cloudProjects.worker.status.unknown', "Unknown");
	}
}

export const enum CloudProjectWorkerSectionId {
	Working = 'working',
	NeedsInput = 'needsInput',
	Failed = 'failed',
	Done = 'done',
	Older = 'older',
}

export interface ICloudProjectWorkerSection {
	readonly id: CloudProjectWorkerSectionId;
	readonly label: string;
	readonly collapsed: boolean;
	readonly workers: readonly ICloudProjectSessionSummary[];
}

function getTime(value: string | undefined): number {
	const time = value ? Date.parse(value) : NaN;
	return Number.isNaN(time) ? 0 : time;
}

/**
 * Sorts workers into sections. Needs Input and Working stay in front whatever their age; a worker that
 * has been quiet for 60 minutes, and a failure older than 72 hours or followed by a completed worker, go to
 * Older, which starts collapsed unless it is the only section with rows.
 */
export function groupCloudProjectWorkers(workers: readonly ICloudProjectSessionSummary[], now: number): ICloudProjectWorkerSection[] {
	const buckets: Record<CloudProjectWorkerSectionId, ICloudProjectSessionSummary[]> = {
		[CloudProjectWorkerSectionId.Working]: [],
		[CloudProjectWorkerSectionId.NeedsInput]: [],
		[CloudProjectWorkerSectionId.Failed]: [],
		[CloudProjectWorkerSectionId.Done]: [],
		[CloudProjectWorkerSectionId.Older]: [],
	};
	const newestFirst = [...workers].sort((a, b) => getTime(b.updatedAt) - getTime(a.updatedAt));
	const latestCompleted = Math.max(0, ...newestFirst.filter(worker => getCloudProjectWorkerState(worker.status) === CloudProjectWorkerState.Completed).map(worker => getTime(worker.updatedAt)));
	for (const worker of newestFirst) {
		const state = getCloudProjectWorkerState(worker.status);
		const updated = getTime(worker.updatedAt);
		const quiet = updated > 0 && now - updated >= CLOUD_PROJECT_WORKER_ENDED_AFTER_MS;
		switch (state) {
			case CloudProjectWorkerState.WaitingForAnswer:
			case CloudProjectWorkerState.NeedsSignIn:
				buckets[CloudProjectWorkerSectionId.NeedsInput].push(worker);
				break;
			case CloudProjectWorkerState.Starting:
			case CloudProjectWorkerState.Running:
				buckets[CloudProjectWorkerSectionId.Working].push(worker);
				break;
			case CloudProjectWorkerState.Failed:
				buckets[updated > 0 && (now - updated > CLOUD_PROJECT_WORKER_OLDER_AFTER_MS || latestCompleted > updated) ? CloudProjectWorkerSectionId.Older : CloudProjectWorkerSectionId.Failed].push(worker);
				break;
			default:
				buckets[quiet ? CloudProjectWorkerSectionId.Older : CloudProjectWorkerSectionId.Done].push(worker);
		}
	}
	const sections: ICloudProjectWorkerSection[] = [
		{ id: CloudProjectWorkerSectionId.Working, label: localize('cloudProjects.workers.section.working', "Working"), collapsed: false, workers: buckets[CloudProjectWorkerSectionId.Working] },
		{ id: CloudProjectWorkerSectionId.NeedsInput, label: localize('cloudProjects.workers.section.needsInput', "Needs Input"), collapsed: false, workers: buckets[CloudProjectWorkerSectionId.NeedsInput] },
		{ id: CloudProjectWorkerSectionId.Failed, label: localize('cloudProjects.workers.section.failed', "Failed Runs"), collapsed: false, workers: buckets[CloudProjectWorkerSectionId.Failed] },
		{ id: CloudProjectWorkerSectionId.Done, label: localize('cloudProjects.workers.section.done', "Done or Resting"), collapsed: false, workers: buckets[CloudProjectWorkerSectionId.Done] },
		{ id: CloudProjectWorkerSectionId.Older, label: localize('cloudProjects.workers.section.older', "Older"), collapsed: true, workers: buckets[CloudProjectWorkerSectionId.Older] },
	];
	return sections.filter(section => section.workers.length > 0);
}

/** Whether a section is folded: the person's own choice wins, otherwise a section that starts collapsed opens when no other section has rows. */
export function isCloudProjectWorkerSectionCollapsed(section: ICloudProjectWorkerSection, sections: readonly ICloudProjectWorkerSection[], userCollapsed: boolean | undefined): boolean {
	if (userCollapsed !== undefined) {
		return userCollapsed;
	}
	return section.collapsed && sections.some(other => other.id !== section.id);
}

/** The message after Archive All Finished, with skipped and failed workers reported separately and never as archived. */
export function describeCloudProjectsArchiveFinishedResult(result: ICloudProjectsArchiveFinishedResult): string {
	if (result.readFailed) {
		return localize('cloudProjects.workers.archiveFinished.readFailed', "The workers could not be read again, so nothing was archived. Refresh and try again.");
	}
	const parts: string[] = [result.archived === 1
		? localize('cloudProjects.workers.archiveFinished.doneOne', "Archived 1 worker.")
		: localize('cloudProjects.workers.archiveFinished.done', "Archived {0} workers.", result.archived)];
	if (result.skipped.length) {
		parts.push(result.skipped.length === 1
			? localize('cloudProjects.workers.archiveFinished.skippedOne', "Skipped 1 worker that is no longer finished or has a descendant that is not finished.")
			: localize('cloudProjects.workers.archiveFinished.skipped', "Skipped {0} workers that are no longer finished or have a descendant that is not finished.", result.skipped.length));
	}
	if (result.failed.length) {
		parts.push(result.failed.length === 1
			? localize('cloudProjects.workers.archiveFinished.failedOne', "1 worker could not be archived; try again.")
			: localize('cloudProjects.workers.archiveFinished.failed', "{0} workers could not be archived; try again.", result.failed.length));
	}
	return parts.join(' ');
}

/** The title of the tab that opens a conversation: the worker's own name when it is known, else the project's. */
export function getCloudProjectSessionTabTitle(workerTitle: string | undefined, projectName: string): string {
	const name = workerTitle?.replace(/\s+/gu, ' ').trim();
	return name || projectName;
}
