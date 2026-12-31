/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { CloudProjectCondition } from './cloudProjectsModel.js';
import { ICloudProjectAutomation } from './cloudProjectsAutomationsTypes.js';
import { getCloudProjectAutomationName } from './cloudProjectsActivity.js';
import { ICloudProjectArtifact, ICloudProjectCapacity, ICloudProjectState, getCloudProjectArtifactTypeFromName } from './cloudProjectsOverviewTypes.js';

/** One line of the header of the Overview. `Notice` lines are drawn with an icon, so meaning never rests on colour alone. */
export const enum CloudProjectHeaderLineKind {
	Info = 'info',
	Notice = 'notice',
}

export interface ICloudProjectHeaderLine {
	readonly kind: CloudProjectHeaderLineKind;
	readonly text: string;
}

function formatReset(resetAt: string | undefined): string | undefined {
	const date = resetAt ? new Date(resetAt) : undefined;
	return date && !Number.isNaN(date.getTime()) ? date.toLocaleTimeString() : undefined;
}

/**
 * What the header of the Overview says. "At capacity" is shown only when the service says so, and a quota wait
 * is shown with its reset time when one is known. Counts the service did not send are left out rather than shown as zero.
 */
export function getCloudProjectHeaderLines(condition: CloudProjectCondition, state: ICloudProjectState | undefined, capacity: ICloudProjectCapacity | undefined): readonly ICloudProjectHeaderLine[] {
	const lines: ICloudProjectHeaderLine[] = [];
	if (condition === CloudProjectCondition.Stopped) {
		lines.push({ kind: CloudProjectHeaderLineKind.Notice, text: localize('cloudProjects.header.stopped', "This project is stopped. Resume it to start new work.") });
	} else if (condition === CloudProjectCondition.CoordinatorPending) {
		lines.push({ kind: CloudProjectHeaderLineKind.Notice, text: localize('cloudProjects.header.pending', "The coordinator has not started yet. Activity appears once it does.") });
	}
	const waiting = capacity?.totals.waiting;
	if (state?.concurrentWorkers.atCapacity || capacity?.concurrentWorkers.atCapacity) {
		lines.push({
			kind: CloudProjectHeaderLineKind.Notice,
			text: waiting ? localize('cloudProjects.header.atCapacityWaiting', "At capacity · {0} waiting to start", waiting) : localize('cloudProjects.header.atCapacity', "At capacity"),
		});
	}
	const gate = capacity?.ownerWait?.gate;
	const limited = capacity?.repositories.find(repository => repository.quotaLimiting);
	if ((gate === 'github_quota') || limited) {
		const reset = formatReset(capacity?.ownerWait?.resetAt ?? limited?.quotaResetAt);
		lines.push({
			kind: CloudProjectHeaderLineKind.Notice,
			text: reset ? localize('cloudProjects.header.quotaResume', "Waiting on a rate limit. Resumes around {0}.", reset) : localize('cloudProjects.header.quota', "Waiting on a rate limit. Resumes when it resets."),
		});
	}
	const workers = state?.workers;
	const counts = [
		workers?.working ? localize('cloudProjects.header.working', "{0} working", workers.working) : undefined,
		workers?.needsAnswer ? localize('cloudProjects.header.needsAnswer', "{0} waiting for an answer", workers.needsAnswer) : undefined,
		workers?.settingUp ? localize('cloudProjects.header.settingUp', "{0} starting", workers.settingUp) : undefined,
	].filter((part): part is string => !!part);
	if (counts.length > 0) {
		lines.push({ kind: CloudProjectHeaderLineKind.Info, text: counts.join(' · ') });
	}
	return lines;
}

/** The folder part of an artifact name, or an empty string for a name without one. */
export function getCloudProjectArtifactFolder(name: string): string {
	const slash = name.lastIndexOf('/');
	return slash < 0 ? '' : name.slice(0, slash);
}

/** The kind shown for an artifact, in plain words such as "Markdown" or "Image", from its name. */
export function getCloudProjectArtifactKind(artifact: Pick<ICloudProjectArtifact, 'name'>): string {
	const type = getCloudProjectArtifactTypeFromName(artifact.name);
	if (type === 'text/markdown') {
		return localize('cloudProjects.library.kind.markdown', "Markdown");
	}
	if (type?.startsWith('image/')) {
		return localize('cloudProjects.library.kind.image', "Image");
	}
	if (type === 'application/pdf') {
		return localize('cloudProjects.library.kind.pdf', "PDF");
	}
	if (type === 'application/json') {
		return localize('cloudProjects.library.kind.json', "JSON");
	}
	if (type?.startsWith('text/')) {
		return localize('cloudProjects.library.kind.text', "Text");
	}
	return localize('cloudProjects.library.kind.file', "File");
}

/** Keeps the artifacts whose name, folder or kind contains every word of the query, ignoring case. */
export function filterCloudProjectArtifacts(artifacts: readonly ICloudProjectArtifact[], query: string): readonly ICloudProjectArtifact[] {
	const words = query.toLowerCase().split(/\s+/u).filter(word => word.length > 0);
	if (words.length === 0) {
		return artifacts;
	}
	return artifacts.filter(artifact => {
		const haystack = `${artifact.name}\n${getCloudProjectArtifactFolder(artifact.name)}\n${getCloudProjectArtifactKind(artifact)}`.toLowerCase();
		return words.every(word => haystack.includes(word));
	});
}

/** Why work waits, in plain words. A reason this version does not know is never shown as it came; it is a neutral sentence. */
function describeWaitingReason(reason: string): string | undefined {
	const value = reason.toLowerCase();
	if (/owner_concurrency|sandbox_capacity/u.test(value)) {
		return localize('cloudProjects.waiting.ownerConcurrency', "All your sessions are in use");
	}
	if (/project_worker_limit/u.test(value)) {
		return localize('cloudProjects.waiting.projectLimit', "This project is at its session limit");
	}
	if (/daily/u.test(value)) {
		return localize('cloudProjects.waiting.daily', "The daily session limit was reached");
	}
	if (/concurrency_cap/u.test(value)) {
		return localize('cloudProjects.waiting.runLimit', "An automation is at its run limit");
	}
	if (/live_sandbox_cap/u.test(value)) {
		return localize('cloudProjects.waiting.cloudLimit', "You're at your cloud session limit");
	}
	if (/mc_request_budget/u.test(value)) {
		return localize('cloudProjects.waiting.busy', "Cloud sessions are busy");
	}
	if (/quota/u.test(value)) {
		return localize('cloudProjects.waiting.githubLimit', "GitHub API limit");
	}
	return undefined;
}

/**
 * The sentence that says why work is waiting, or `undefined` when nothing is. It comes from the capacity read: the owner's
 * concurrency, the daily limit, the quota and the reasons of the backlog. Reasons it does not know add a neutral sentence.
 */
export function getCloudProjectWaitingExplanation(condition: CloudProjectCondition, state: ICloudProjectState | undefined, capacity: ICloudProjectCapacity | undefined): string | undefined {
	if (condition === CloudProjectCondition.Stopped) {
		return localize('cloudProjects.waiting.stopped', "Work is not starting because this project is stopped.");
	}
	const waitingReasons = [...(capacity?.repositories.flatMap(repository => repository.backlogReasons) ?? []), ...(capacity?.ownerWait?.gate ? [capacity.ownerWait.gate] : [])];
	const waiting = (capacity?.totals.waiting ?? 0) + (capacity?.totals.queued ?? 0);
	// A limit that is reached does not say that anything waits for it.
	if (waiting === 0 && waitingReasons.length === 0) {
		return undefined;
	}
	const reasons = new Set<string>();
	for (const reason of waitingReasons) {
		const text = describeWaitingReason(reason);
		if (text) {
			reasons.add(text);
		}
	}
	const owner = capacity?.ownerConcurrency;
	if (owner?.limit !== undefined && owner.inUse !== undefined && owner.inUse >= owner.limit) {
		reasons.add(describeWaitingReason('owner_concurrency')!);
	}
	if (capacity?.repositories.some(repository => repository.quotaLimiting)) {
		reasons.add(describeWaitingReason('github_quota')!);
	}
	if (state?.dailyWorkerCap !== undefined && state.usage?.remaining !== undefined && state.usage.remaining <= 0) {
		reasons.add(describeWaitingReason('daily')!);
	}
	if (reasons.size === 0) {
		return localize('cloudProjects.waiting.unknown', "Some work is waiting to start.");
	}
	return localize('cloudProjects.waiting.because', "Work is waiting to start: {0}.", [...reasons].join('; '));
}

/** One automation on the strip of the Overview. */
export interface ICloudProjectAutomationStripRow {
	readonly key: string;
	readonly name: string;
	readonly enabled: boolean;
	readonly running: number;
	/** Whether {@link running} is exact; when false it is a lower bound. */
	readonly runningComplete: boolean;
	/** The result of the last run in words, or `undefined` when it never ran. */
	readonly lastRun?: string;
	/** Whether the automation ran at all, including a run that is going now. */
	readonly hasRun: boolean;
	readonly lastRunAt?: string;
}

function describeLastRun(lastRun: NonNullable<ICloudProjectAutomation['lastRun']>): string {
	const state = lastRun.state.toLowerCase();
	const outcome = (lastRun.outcome ?? '').toLowerCase();
	if (/^(?:running|queued|pending|starting)$/u.test(state)) {
		return localize('cloudProjects.automationRun.running', "Running");
	}
	if (/fail|error/u.test(outcome) || /fail|error/u.test(state)) {
		return localize('cloudProjects.automationRun.failed', "Failed");
	}
	if (/skip/u.test(outcome)) {
		return localize('cloudProjects.automationRun.skipped', "Skipped");
	}
	if (/cancel|stop/u.test(outcome)) {
		return localize('cloudProjects.automationRun.cancelled', "Stopped");
	}
	if (/complete|succe|done/u.test(`${state} ${outcome}`)) {
		return localize('cloudProjects.automationRun.completed', "Completed");
	}
	return localize('cloudProjects.automationRun.other', "Ran");
}

/** The running-now text of a strip row; counts that are not complete are lower bounds and never read as none running. */
export function getCloudProjectAutomationRunningText(row: Pick<ICloudProjectAutomationStripRow, 'running' | 'runningComplete'>): string | undefined {
	if (row.runningComplete) {
		return row.running > 0 ? localize('cloudProjects.overview.automationRunning', "{0} running now", row.running) : undefined;
	}
	return row.running > 0
		? localize('cloudProjects.overview.automationRunningAtLeast', "At least {0} running now", row.running)
		: localize('cloudProjects.overview.automationRunningUnknown', "Running count unknown");
}

/** The strip: every automation with whether it is on, its last result and whether it runs now, newest run first. */
export function getCloudProjectAutomationStrip(automations: readonly ICloudProjectAutomation[]): readonly ICloudProjectAutomationStripRow[] {
	return automations.map(automation => ({
		key: `${automation.repositoryId}/${automation.automationId}`,
		name: getCloudProjectAutomationName(automation.name),
		enabled: automation.enabled,
		running: automation.activeRuns.running,
		runningComplete: automation.activeRuns.complete,
		hasRun: !!automation.lastRun || automation.activeRuns.running > 0,
		// A run that is going is already said by the running count.
		lastRun: automation.lastRun && !(automation.activeRuns.running > 0 && /^(?:running|queued|pending|starting)$/u.test(automation.lastRun.state.toLowerCase())) ? describeLastRun(automation.lastRun) : undefined,
		lastRunAt: automation.lastRun?.updatedAt ?? automation.lastRun?.createdAt,
	})).sort((a, b) => (b.running - a.running) || (Date.parse(b.lastRunAt ?? '') || 0) - (Date.parse(a.lastRunAt ?? '') || 0));
}
