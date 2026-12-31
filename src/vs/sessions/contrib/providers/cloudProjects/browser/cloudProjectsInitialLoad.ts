/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { IWorkbenchContribution } from '../../../../../workbench/common/contributions.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { IWorkbenchLayoutService, Parts } from '../../../../../workbench/services/layout/browser/layoutService.js';

/**
 * Loads the projects of a window that starts without its Sessions list, where the Projects view, which otherwise loads
 * them, doesn't show. A restored coordinator chat stays blank until its project is known.
 */
export class CloudProjectsInitialLoadContribution implements IWorkbenchContribution {
	static readonly ID = 'sessions.contrib.cloudProjectsInitialLoad';

	constructor(
		@ICloudProjectsService cloudProjectsService: ICloudProjectsService,
		@IWorkbenchLayoutService layoutService: IWorkbenchLayoutService,
	) {
		if (cloudProjectsService.enabled && !layoutService.isVisible(Parts.SIDEBAR_PART)) {
			void cloudProjectsService.model.refresh({ background: true });
		}
	}
}
