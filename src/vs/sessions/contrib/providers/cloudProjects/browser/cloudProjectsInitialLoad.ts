/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { IWorkbenchContribution } from '../../../../../workbench/common/contributions.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { IViewsService } from '../../../../../workbench/services/views/common/viewsService.js';
import { CLOUD_PROJECTS_VIEW_ID } from './cloudProjectsView.js';

/**
 * Loads the projects of a window that starts without showing the Projects view, which otherwise loads them: the Sessions
 * list is hidden, or the view is collapsed or hidden in it. A restored coordinator chat stays blank until its project is
 * known, and gives way to a new session when that takes too long.
 */
export class CloudProjectsInitialLoadContribution implements IWorkbenchContribution {
	static readonly ID = 'sessions.contrib.cloudProjectsInitialLoad';

	constructor(
		@ICloudProjectsService cloudProjectsService: ICloudProjectsService,
		@IViewsService viewsService: IViewsService,
	) {
		if (cloudProjectsService.enabled && !viewsService.isViewVisible(CLOUD_PROJECTS_VIEW_ID)) {
			void cloudProjectsService.model.refresh({ background: true });
		}
	}
}
