/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { upcastPartial } from '../../../../../../base/test/common/mock.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../base/test/common/utils.js';
import { ICloudProjectsService } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { CloudProjectsModel } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsModel.js';
import { IWorkbenchLayoutService, Parts } from '../../../../../../workbench/services/layout/browser/layoutService.js';
import { CloudProjectsInitialLoadContribution } from '../../browser/cloudProjectsInitialLoad.js';

suite('CloudProjectsInitialLoadContribution', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('loads the projects at startup only while Cloud Projects is on and the Sessions list is hidden', () => {
		const loads = (enabled: boolean, sessionsListVisible: boolean) => {
			let count = 0;
			new CloudProjectsInitialLoadContribution(
				upcastPartial<ICloudProjectsService>({ enabled, model: upcastPartial<CloudProjectsModel>({ refresh: async () => { count++; } }) }),
				upcastPartial<IWorkbenchLayoutService>({ isVisible: (part: Parts) => part === Parts.SIDEBAR_PART && sessionsListVisible }),
			);
			return count;
		};

		assert.deepStrictEqual({ hidden: loads(true, false), visible: loads(true, true), off: loads(false, false) }, { hidden: 1, visible: 0, off: 0 });
	});
});
