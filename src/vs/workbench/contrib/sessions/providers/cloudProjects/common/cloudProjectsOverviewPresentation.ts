/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { CloudProjectCondition } from './cloudProjectsModel.js';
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

/** The kind shown for an artifact, such as `text/markdown`, from its name. */
export function getCloudProjectArtifactKind(artifact: Pick<ICloudProjectArtifact, 'name'>): string {
	return getCloudProjectArtifactTypeFromName(artifact.name) ?? localize('cloudProjects.library.otherKind', "Other");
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
