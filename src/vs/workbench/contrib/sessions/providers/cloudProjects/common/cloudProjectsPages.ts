/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { ICloudProject } from './cloudProjects.js';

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
