/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { ICloudProject } from './cloudProjects.js';
import { ICloudProjectsDataProvider } from './cloudProjectsDataClient.js';
import { ICloudProjectActivityRow, ICloudProjectLibraryItem, ICloudProjectLinkedItem, ICloudProjectsPage } from './cloudProjectsDataModels.js';
import { CloudProjectsPagedModel } from './cloudProjectsPagedModel.js';
import { CloudProjectCondition, getCloudProjectCondition } from './cloudProjectsModel.js';
import { ICloudProjectsPageParams } from './cloudProjectsPaths.js';

const pageSize = 25;

/** Polling reads the first page only. It is skipped for a project that is stopped or has no coordinator yet. */
function canPollProject(project: ICloudProject): boolean {
	return getCloudProjectCondition(project) === CloudProjectCondition.Ready;
}

/** The recent activity of one project, newest first, read a page at a time. */
export class CloudProjectsOverviewModel extends CloudProjectsPagedModel<ICloudProjectActivityRow> {

	constructor(
		private readonly _provider: ICloudProjectsDataProvider,
		readonly project: ICloudProject,
	) {
		super();
	}

	/** Whether the project is stopped or its coordinator has not started. Both are shown above the activity. */
	get condition(): CloudProjectCondition {
		return getCloudProjectCondition(this.project);
	}

	/** The issues and pull requests the loaded activity links to, each listed once. */
	get linkedItems(): readonly ICloudProjectLinkedItem[] {
		const byUrl = new Map<string, ICloudProjectLinkedItem>();
		for (const row of this.items) {
			for (const link of row.links) {
				if (!byUrl.has(link.url)) {
					byUrl.set(link.url, link);
				}
			}
		}
		return [...byUrl.values()];
	}

	protected override get _canPoll(): boolean {
		return super._canPoll && canPollProject(this.project);
	}

	protected _fetch(page: ICloudProjectsPageParams): Promise<ICloudProjectsPage<ICloudProjectActivityRow>> {
		return this._provider.listActivityPage(this.project.projectId, { limit: pageSize, cursor: page.cursor });
	}

	protected _key(item: ICloudProjectActivityRow): string {
		return item.activityId;
	}
}

/** The outputs and artifacts of one project. */
export class CloudProjectsLibraryModel extends CloudProjectsPagedModel<ICloudProjectLibraryItem> {

	constructor(
		private readonly _provider: ICloudProjectsDataProvider,
		readonly project: ICloudProject,
	) {
		super();
	}

	protected override get _canPoll(): boolean {
		return super._canPoll && canPollProject(this.project);
	}

	protected _fetch(page: ICloudProjectsPageParams): Promise<ICloudProjectsPage<ICloudProjectLibraryItem>> {
		return this._provider.listLibraryPage(this.project.projectId, { limit: pageSize, cursor: page.cursor });
	}

	protected _key(item: ICloudProjectLibraryItem): string {
		return `${item.kind}:${item.id}`;
	}
}
