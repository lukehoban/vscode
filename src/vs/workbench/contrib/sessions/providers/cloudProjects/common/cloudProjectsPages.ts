/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { ICloudProject } from './cloudProjects.js';

/** What a page tab shows. A page without a project, such as the account settings, has no row in the project tree. */
export interface ICloudProjectPage {
	readonly projectId: string | undefined;
	readonly sectionId: string;
}

/** A visible row of the project tree. */
export interface ICloudProjectsTreeRow {
	readonly id: string;
	/** The project of the row, when it belongs to one. */
	readonly projectId?: string;
	/** The section the row opens; a project row, a group or a conversation has none. */
	readonly sectionId?: string;
	readonly isProject?: boolean;
}

/**
 * Finds the row that stands for the page in front: the row of its section, or the row of its project while that is
 * collapsed. A project can be listed twice, so the copy that has the selection wins. With `rowsChanged` the page is the
 * same as before and only the rows differ, so what the user selected since is kept. `selection` is what to select, or
 * `undefined` to leave the selection alone; `found` is `false` while the row of the section itself is not visible.
 */
export function getCloudProjectsTreeSelection(rows: readonly ICloudProjectsTreeRow[], selectedId: string | undefined, page: ICloudProjectPage | undefined, rowsChanged = false): { readonly selection: readonly string[] | undefined; readonly found: boolean } {
	const selected = rows.find(row => row.id === selectedId);
	const projectId = page?.projectId;
	if (page && projectId !== undefined) {
		const matches = (row: ICloudProjectsTreeRow) => row.projectId === projectId && row.sectionId === page.sectionId;
		const listing = selected?.projectId === projectId ? rows.slice(0, rows.indexOf(selected) + 1).findLast(row => row.isProject) : undefined;
		const sections = rows.filter(matches);
		const section = sections.find(row => listing && row.id.startsWith(`${listing.id}/`)) ?? sections[0];
		const target = section ?? listing ?? rows.find(row => row.isProject && row.projectId === projectId);
		if (target) {
			const keep = target.id === selectedId || rowsChanged && !!selected && !(selected.isProject && selected.projectId === projectId);
			return { selection: keep ? undefined : [target.id], found: !!section };
		}
	}
	// The selected section is no longer in front. Its row may also be gone, with its project collapsed.
	return { selection: selectedId !== undefined && (!selected || selected.sectionId !== undefined) ? [] : undefined, found: !projectId };
}

/** Writes what a page tab needs to come back before the projects are listed again. */
export function serializeCloudProjectPage(project: ICloudProject): string {
	const { projectId, name, createdAt, updatedAt, orchestrator, repositories, coordinator } = project;
	return JSON.stringify({ projectId, name, createdAt, updatedAt, orchestrator, repositories, coordinator: coordinator?.sessionId ? { sessionId: coordinator.sessionId } : undefined });
}

/** Reads what {@link serializeCloudProjectPage} wrote, or `undefined` when it is not usable, so that the tab is dropped. */
export function deserializeCloudProjectPage(serialized: string): ICloudProject | undefined {
	try {
		const value: Partial<ICloudProject> | null = JSON.parse(serialized);
		if (typeof value?.projectId !== 'string' || typeof value.name !== 'string' || !Array.isArray(value.repositories?.repositories)) {
			return undefined;
		}
		return {
			projectId: value.projectId,
			name: value.name,
			createdAt: value.createdAt ?? '',
			updatedAt: value.updatedAt ?? '',
			orchestrator: value.orchestrator,
			coordinator: typeof value.coordinator?.sessionId === 'string' ? { sessionId: value.coordinator.sessionId } : undefined,
			repositories: value.repositories,
		};
	} catch {
		return undefined;
	}
}
