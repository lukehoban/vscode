/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { ICloudProject } from './cloudProjects.js';

/** How many recently opened projects are remembered. */
export const CLOUD_PROJECTS_MAX_RECENT = 10;

/** The projects a person pinned and the ones opened last, newest first. Both only live on this device. */
export interface ICloudProjectsPinState {
	readonly pinned: readonly string[];
	readonly recent: readonly string[];
}

/** Reads a stored list of identifiers, ignoring anything that is not a list of text. */
export function parseCloudProjectIdList(raw: string | undefined): readonly string[] {
	try {
		const value: unknown = raw ? JSON.parse(raw) : undefined;
		return Array.isArray(value) ? [...new Set(value.filter((id): id is string => typeof id === 'string' && !!id))] : [];
	} catch {
		return [];
	}
}

export function togglePinnedCloudProject(pinned: readonly string[], projectId: string): readonly string[] {
	return pinned.includes(projectId) ? pinned.filter(id => id !== projectId) : [...pinned, projectId];
}

/** Moves the project to the front of the recently opened ones and keeps only the last few. */
export function recordOpenedCloudProject(recent: readonly string[], projectId: string): readonly string[] {
	return [projectId, ...recent.filter(id => id !== projectId)].slice(0, CLOUD_PROJECTS_MAX_RECENT);
}

/** Lists pinned projects first, in the order they were pinned, then the others in their given order. */
export function sortPinnedCloudProjectsFirst(projects: readonly ICloudProject[], pinned: readonly string[]): readonly ICloudProject[] {
	const rank = (project: ICloudProject) => {
		const index = pinned.indexOf(project.projectId);
		return index < 0 ? Number.MAX_SAFE_INTEGER : index;
	};
	return projects.map((project, index) => ({ project, index })).sort((a, b) => rank(a.project) - rank(b.project) || a.index - b.index).map(entry => entry.project);
}

/** Lists every project once: the pinned ones first, then the recently opened ones, then the others in their given order. */
export function sortCloudProjectsForFlatList(projects: readonly ICloudProject[], { pinned, recent }: ICloudProjectsPinState): readonly ICloudProject[] {
	return sortPinnedCloudProjectsFirst(projects, [...pinned, ...recent.filter(id => !pinned.includes(id))]);
}

/** The recently opened projects that are still listed, newest first. */
export function getRecentCloudProjects(projects: readonly ICloudProject[], recent: readonly string[]): readonly ICloudProject[] {
	return recent.map(id => projects.find(project => project.projectId === id)).filter((project): project is ICloudProject => !!project);
}
