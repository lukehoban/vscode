/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProject } from '../../common/cloudProjects.js';
import { sortCloudProjectsForFlatList } from '../../common/cloudProjectsPins.js';

suite('Cloud Projects pins', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('the flat list shows pinned projects, then recent ones, then the rest, each project once', () => {
		const projects = ['a', 'b', 'c', 'd', 'e'].map((projectId): ICloudProject => ({ projectId, name: projectId, createdAt: '', updatedAt: '', repositories: { mode: 'selected', repositories: [] } }));
		assert.deepStrictEqual(sortCloudProjectsForFlatList(projects, { pinned: ['d'], recent: ['c', 'd', 'gone', 'b'] }).map(project => project.projectId), ['d', 'c', 'b', 'a', 'e']);
	});
});
