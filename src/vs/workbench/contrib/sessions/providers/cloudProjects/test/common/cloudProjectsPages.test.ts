/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProject } from '../../common/cloudProjects.js';
import { deserializeCloudProjectPage, serializeCloudProjectPage } from '../../common/cloudProjectsPages.js';

suite('Cloud Projects page tabs', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('a stored tab gives back the project, and unusable data gives nothing', () => {
		const project: ICloudProject = {
			projectId: 'p', name: 'Project', createdAt: 'c', updatedAt: 'u', orchestrator: undefined,
			coordinator: { sessionId: 's' }, repositories: { mode: 'selected', repositories: [] },
		};
		assert.deepStrictEqual([
			deserializeCloudProjectPage(serializeCloudProjectPage(project)),
			deserializeCloudProjectPage(serializeCloudProjectPage({ ...project, coordinator: undefined })),
			...['', 'null', '{}', '{"projectId":"p","name":"Project"}'].map(deserializeCloudProjectPage),
		], [project, { ...project, coordinator: undefined }, undefined, undefined, undefined, undefined]);
	});
});
