/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { upcastPartial } from '../../../../../../base/test/common/mock.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../base/test/common/utils.js';
import { ICloudProjectsService } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { CloudProjectsModel } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsModel.js';
import { IViewsService } from '../../../../../../workbench/services/views/common/viewsService.js';
import { CloudProjectsInitialLoadContribution } from '../../browser/cloudProjectsInitialLoad.js';
import { CLOUD_PROJECTS_VIEW_ID } from '../../browser/cloudProjectsView.js';

suite('CloudProjectsInitialLoadContribution', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('loads the projects at startup only while Cloud Projects is on and the Projects view does not show', () => {
		const loads = (enabled: boolean, visibleViews: readonly string[]) => {
			const refreshes: unknown[] = [];
			new CloudProjectsInitialLoadContribution(
				upcastPartial<ICloudProjectsService>({ enabled, model: upcastPartial<CloudProjectsModel>({ refresh: async options => { refreshes.push(options); } }) }),
				upcastPartial<IViewsService>({ isViewVisible: id => visibleViews.includes(id) }),
			);
			return refreshes;
		};

		assert.deepStrictEqual({
			listHidden: loads(true, []),
			projectsCollapsed: loads(true, ['sessions.list']),
			projectsVisible: loads(true, [CLOUD_PROJECTS_VIEW_ID]),
			off: loads(false, []),
		}, {
			listHidden: [{ background: true }],
			projectsCollapsed: [{ background: true }],
			projectsVisible: [],
			off: [],
		});
	});
});
