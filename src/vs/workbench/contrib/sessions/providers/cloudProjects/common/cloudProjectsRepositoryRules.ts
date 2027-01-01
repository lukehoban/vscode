/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { ICloudProject, ICloudProjectRepository } from './cloudProjects.js';

export const CLOUD_PROJECT_MAX_REPOSITORIES = 50;

/** The GitHub owner of a repository, from its `owner/name`. Owners are not case sensitive. */
export function getCloudProjectRepositoryOwner(fullName: string): string {
	const separator = fullName.indexOf('/');
	return (separator < 0 ? fullName : fullName.slice(0, separator)).toLowerCase();
}

/** Whether the repositories of the project can be edited: the project is writable, its list is chosen by the person and it is complete. */
export function canEditCloudProjectRepositories(project: ICloudProject, writable: boolean): boolean {
	return writable && project.repositories.mode === 'selected' && !project.repositories.truncated;
}

/** The last repository of a project is never removed. */
export function canRemoveCloudProjectRepository(repositoryCount: number): boolean {
	return repositoryCount > 1;
}

export const enum CloudProjectRepositoryAddProblem {
	TooMany = 'tooMany',
	MixedOwners = 'mixedOwners',
}

/** Returns why the repositories cannot be added to the project, or `undefined` when they can. All repositories of a project share one owner. */
export function getCloudProjectRepositoryAddProblem(current: readonly ICloudProjectRepository[], added: readonly ICloudProjectRepository[]): CloudProjectRepositoryAddProblem | undefined {
	const currentIds = new Set(current.map(repository => repository.repositoryId));
	const newRepositories = added.filter(repository => !currentIds.has(repository.repositoryId));
	if (current.length + newRepositories.length > CLOUD_PROJECT_MAX_REPOSITORIES) {
		return CloudProjectRepositoryAddProblem.TooMany;
	}
	const owners = new Set([...current, ...newRepositories].map(repository => getCloudProjectRepositoryOwner(repository.fullName)));
	return owners.size > 1 ? CloudProjectRepositoryAddProblem.MixedOwners : undefined;
}

/** What the settings of a project show, so a refresh that changed nothing visible does not rebuild the page. */
export function getCloudProjectSettingsSignature(project: ICloudProject | undefined, writable: boolean): string {
	return JSON.stringify([project, writable]);
}
