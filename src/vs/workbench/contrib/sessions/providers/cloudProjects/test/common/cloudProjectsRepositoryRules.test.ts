/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProject, ICloudProjectRepository } from '../../common/cloudProjects.js';
import { canEditCloudProjectRepositories, canRemoveCloudProjectRepository, CLOUD_PROJECT_MAX_REPOSITORIES, CloudProjectRepositoryAddProblem, getCloudProjectRepositoryAddProblem, getCloudProjectSettingsSignature } from '../../common/cloudProjectsRepositoryRules.js';

suite('Cloud Projects repository rules', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	const repository = (id: string, fullName: string): ICloudProjectRepository => ({ repositoryId: id, fullName });
	const project = (mode: string, truncated?: boolean): ICloudProject => ({
		projectId: 'p', name: 'n', createdAt: '', updatedAt: '', repositories: { mode, repositories: [], truncated },
	});

	test('repositories are edited only when writable, selected and complete', () => {
		assert.deepStrictEqual([
			canEditCloudProjectRepositories(project('selected'), true),
			canEditCloudProjectRepositories(project('selected', false), true),
			canEditCloudProjectRepositories(project('selected'), false),
			canEditCloudProjectRepositories(project('all'), true),
			canEditCloudProjectRepositories(project('selected', true), true),
		], [true, true, false, false, false]);
	});

	test('the last repository is never removed', () => {
		assert.deepStrictEqual([canRemoveCloudProjectRepository(0), canRemoveCloudProjectRepository(1), canRemoveCloudProjectRepository(2)], [false, false, true]);
	});

	test('all repositories share one owner, ignoring case', () => {
		const current = [repository('1', 'Contoso/api')];
		assert.deepStrictEqual([
			getCloudProjectRepositoryAddProblem(current, [repository('2', 'contoso/web')]),
			getCloudProjectRepositoryAddProblem(current, [repository('3', 'fabrikam/web')]),
			getCloudProjectRepositoryAddProblem(current, [repository('2', 'contoso/web'), repository('3', 'fabrikam/x')]),
		], [undefined, CloudProjectRepositoryAddProblem.MixedOwners, CloudProjectRepositoryAddProblem.MixedOwners]);
	});

	test('at most 50 repositories, not counting ones already present', () => {
		const current = Array.from({ length: CLOUD_PROJECT_MAX_REPOSITORIES }, (_, i) => repository(String(i), `contoso/r${i}`));
		assert.deepStrictEqual([
			getCloudProjectRepositoryAddProblem(current, [repository('new', 'contoso/new')]),
			getCloudProjectRepositoryAddProblem(current, [repository('0', 'contoso/r0')]),
		], [CloudProjectRepositoryAddProblem.TooMany, undefined]);
	});

	test('a refresh that changed nothing shown has the same signature', () => {
		const same = (value: ICloudProject) => ({ ...value, repositories: { ...value.repositories } });
		assert.deepStrictEqual([
			getCloudProjectSettingsSignature(same(project('selected')), true) === getCloudProjectSettingsSignature(project('selected'), true),
			getCloudProjectSettingsSignature(project('selected'), true) === getCloudProjectSettingsSignature(project('selected'), false),
			getCloudProjectSettingsSignature(project('selected'), true) === getCloudProjectSettingsSignature(project('all'), true),
		], [true, false, false]);
	});
});
