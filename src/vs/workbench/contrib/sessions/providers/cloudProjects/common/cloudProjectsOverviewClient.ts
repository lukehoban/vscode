/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { ICloudProjectActivity, parseCloudProjectActivity } from './cloudProjectsActivity.js';
import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { ICloudProjectsPage, parseCloudProjectsInboxSummary } from './cloudProjectsDataModels.js';
import {
	CLOUD_PROJECTS_MAX_ARTIFACT_BYTES,
	createCloudProjectArtifactContent,
	ICloudProjectArtifact,
	ICloudProjectArtifactContent,
	ICloudProjectCapacity,
	ICloudProjectDigest,
	ICloudProjectOutputCounts,
	ICloudProjectOutputsPage,
	ICloudProjectState,
	parseCloudProjectArtifactPage,
	parseCloudProjectCapacity,
	parseCloudProjectDigest,
	isSameArtifactVersion,
	parseCloudProjectOutputCounts,
	parseCloudProjectOutputsPage,
	parseCloudProjectState,
} from './cloudProjectsOverviewTypes.js';
import { cloudProjectsPaths, ICloudProjectsPageParams } from './cloudProjectsPaths.js';

export interface ICloudProjectOutputCountsOptions {
	readonly bucket: 'hour' | 'day';
	readonly since: string;
	readonly until: string;
}

/**
 * The reads behind a project's Overview and Library. Every method only reads, apart from {@link markLooked}, so none
 * of them starts a sandbox.
 */
export interface ICloudProjectOverviewProvider {
	getState(projectId: string): Promise<ICloudProjectState>;
	getCapacity(projectId: string): Promise<ICloudProjectCapacity>;
	getDigest(projectId: string, since?: string): Promise<ICloudProjectDigest>;
	/** The outputs of the project, newest first. */
	listOutputs(projectId: string, page?: ICloudProjectsPageParams): Promise<ICloudProjectOutputsPage>;
	/** The sessions of the project, a page at a time. */
	getActivity(projectId: string, page?: ICloudProjectsPageParams): Promise<ICloudProjectActivity>;
	getOutputCounts(projectId: string, options: ICloudProjectOutputCountsOptions): Promise<ICloudProjectOutputCounts>;
	/** Counts the open inbox items of the project. There is no route that is specific to them, so this reads the inbox summary. */
	getNeedsYouCount(projectId: string): Promise<number>;
	/** Marks the overview as looked at, which the next digest is relative to. */
	markLooked(projectId: string): Promise<void>;
	listArtifacts(projectId: string, page?: ICloudProjectsPageParams): Promise<ICloudProjectsPage<ICloudProjectArtifact>>;
	/** Downloads up to 8 MiB. A larger artifact fails with `content_too_large`, and one that changed since it was listed with `artifact_changed`. */
	downloadArtifact(artifact: Pick<ICloudProjectArtifact, 'tag' | 'name' | 'etag'>): Promise<ICloudProjectArtifactContent>;
}

export class CloudProjectOverviewClient implements ICloudProjectOverviewProvider {

	constructor(private readonly _api: CloudProjectsApiClient) { }

	async getState(projectId: string): Promise<ICloudProjectState> {
		return parseCloudProjectState(await this._api.get<unknown>(cloudProjectsPaths.projectState(projectId)));
	}

	async getCapacity(projectId: string): Promise<ICloudProjectCapacity> {
		return parseCloudProjectCapacity(await this._api.get<unknown>(cloudProjectsPaths.projectCapacity(projectId)));
	}

	async getDigest(projectId: string, since?: string): Promise<ICloudProjectDigest> {
		return parseCloudProjectDigest(await this._api.get<unknown>(cloudProjectsPaths.projectDigest(projectId, since)));
	}

	async listOutputs(projectId: string, page: ICloudProjectsPageParams = {}): Promise<ICloudProjectOutputsPage> {
		return parseCloudProjectOutputsPage(await this._api.get<unknown>(cloudProjectsPaths.projectOutputs(projectId, { order: 'newest', limit: page.limit, cursor: page.cursor })));
	}

	async getActivity(projectId: string, page: ICloudProjectsPageParams = {}): Promise<ICloudProjectActivity> {
		return parseCloudProjectActivity(await this._api.get<unknown>(cloudProjectsPaths.projectActivity(projectId, page)));
	}

	async getOutputCounts(projectId: string, options: ICloudProjectOutputCountsOptions): Promise<ICloudProjectOutputCounts> {
		return parseCloudProjectOutputCounts(await this._api.get<unknown>(cloudProjectsPaths.projectOutputs(projectId, { order: 'newest', limit: 1, bucket: options.bucket, since: options.since, until: options.until })));
	}

	async getNeedsYouCount(projectId: string): Promise<number> {
		return parseCloudProjectsInboxSummary(await this._api.get<unknown>(cloudProjectsPaths.inbox())).projects.find(project => project.projectId === projectId)?.open ?? 0;
	}

	async markLooked(projectId: string): Promise<void> {
		await this._api.write(cloudProjectsPaths.projectLooked(projectId), {}, { method: 'PUT', idField: 'none' });
	}

	async listArtifacts(projectId: string, page: ICloudProjectsPageParams = {}): Promise<ICloudProjectsPage<ICloudProjectArtifact>> {
		return parseCloudProjectArtifactPage(await this._api.get<unknown>(cloudProjectsPaths.projectArtifacts(projectId, page)));
	}

	async downloadArtifact(artifact: Pick<ICloudProjectArtifact, 'tag' | 'name' | 'etag'>): Promise<ICloudProjectArtifactContent> {
		const { bytes, contentType, etag } = await this._api.getBytes(cloudProjectsPaths.artifact(artifact.tag, artifact.name, artifact.etag), CLOUD_PROJECTS_MAX_ARTIFACT_BYTES);
		if (!isSameArtifactVersion(artifact.etag, etag)) {
			throw new CloudProjectsApiError(localize('cloudProjects.library.changed', "This file changed. Refresh and try again."), 'artifact_changed', undefined, false);
		}
		return createCloudProjectArtifactContent(bytes, contentType, artifact.name);
	}
}
