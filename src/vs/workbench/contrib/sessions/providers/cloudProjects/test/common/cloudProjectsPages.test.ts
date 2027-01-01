/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProject } from '../../common/cloudProjects.js';
import { deserializeCloudProjectPage, getCloudProjectsTreeSelection, ICloudProjectsTreeRow, serializeCloudProjectPage } from '../../common/cloudProjectsPages.js';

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

	function rows(listing: string, projectId: string, expanded: boolean): ICloudProjectsTreeRow[] {
		const id = `${listing}/${projectId}`;
		return [
			{ id, projectId, isProject: true },
			...(expanded ? [{ id: `${id}/inbox`, projectId, sectionId: 'inbox' }, { id: `${id}/section/library`, projectId, sectionId: 'library' }, { id: `${id}/sessions`, projectId }] : []),
		];
	}

	test('the tree selects the row of the page in front, or its collapsed project', () => {
		const library = { projectId: 'a', sectionId: 'library' };
		const both = [{ id: 'recent' }, ...rows('recent', 'a', true), { id: 'mine' }, ...rows('mine', 'a', true), ...rows('mine', 'b', false)];
		assert.deepStrictEqual({
			otherTab: getCloudProjectsTreeSelection(rows('mine', 'a', true), 'mine/a/inbox', library),
			sameTab: getCloudProjectsTreeSelection(rows('mine', 'a', true), 'mine/a/section/library', library),
			listedTwice: getCloudProjectsTreeSelection(both, 'mine/a/inbox', library),
			nothingSelected: getCloudProjectsTreeSelection(both, undefined, library),
			expandedCopy: getCloudProjectsTreeSelection([...rows('recent', 'a', false), ...rows('mine', 'a', true)], undefined, library),
			collapsed: getCloudProjectsTreeSelection([...rows('mine', 'a', false), ...rows('mine', 'b', true)], 'mine/b/inbox', library),
			hidden: getCloudProjectsTreeSelection([{ id: 'mine' }], 'mine/a/inbox', library),
			accountSettings: getCloudProjectsTreeSelection(rows('mine', 'a', true), 'mine/a/inbox', { projectId: undefined, sectionId: 'settings' }),
			conversation: getCloudProjectsTreeSelection(rows('mine', 'a', true), 'mine/a/sessions', undefined),
		}, {
			otherTab: { selection: ['mine/a/section/library'], found: true },
			sameTab: { selection: undefined, found: true },
			listedTwice: { selection: ['mine/a/section/library'], found: true },
			nothingSelected: { selection: ['recent/a/section/library'], found: true },
			expandedCopy: { selection: ['mine/a/section/library'], found: true },
			collapsed: { selection: ['mine/a'], found: false },
			hidden: { selection: [], found: false },
			accountSettings: { selection: [], found: true },
			conversation: { selection: undefined, found: true },
		});
	});

	test('rows that load later are selected, without undoing what the user selected', () => {
		const library = { projectId: 'a', sectionId: 'library' };
		const loaded = [...rows('mine', 'a', true), ...rows('mine', 'b', true)];
		assert.deepStrictEqual({
			firstLoad: getCloudProjectsTreeSelection(loaded, undefined, library, true).selection,
			expandedAgain: getCloudProjectsTreeSelection(loaded, 'mine/a', library, true).selection,
			userSelection: getCloudProjectsTreeSelection(loaded, 'mine/b', library, true).selection,
			userSelectionWhileCollapsed: getCloudProjectsTreeSelection([...rows('mine', 'a', false), ...rows('mine', 'b', false)], 'mine/b', library, true).selection,
		}, {
			firstLoad: ['mine/a/section/library'],
			expandedAgain: ['mine/a/section/library'],
			userSelection: undefined,
			userSelectionWhileCollapsed: undefined,
		});
	});
});
