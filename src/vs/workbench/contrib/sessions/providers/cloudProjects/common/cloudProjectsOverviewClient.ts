/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { ICloudProjectsPage } from './cloudProjectsDataModels.js';
import {
	CLOUD_PROJECTS_MAX_ARTIFACT_BYTES,
	createCloudProjectArtifactContent,
	ICloudProjectArtifact,
	ICloudProjectArtifactContent,
	ICloudProjectCapacity,
	ICloudProjectDigest,
	ICloudProjectReceipt,
	ICloudProjectState,
	parseCloudProjectArtifactPage,
	parseCloudProjectCapacity,
	parseCloudProjectDigest,
	parseCloudProjectNeedsYou,
	parseCloudProjectReceiptPage,
	parseCloudProjectState,
} from './cloudProjectsOverviewTypes.js';
import { cloudProjectsPaths, ICloudProjectsPageParams } from './cloudProjectsPaths.js';

export interface ICloudProjectReceiptsOptions extends ICloudProjectsPageParams {
	readonly kind?: string;
}

/**
 * The reads behind a project's Overview and Library. Every method only reads, apart from {@link markLooked}, so none
 * of them starts a sandbox.
 */
export interface ICloudProjectOverviewProvider {
	getState(projectId: string): Promise<ICloudProjectState>;
	getCapacity(projectId: string): Promise<ICloudProjectCapacity>;
	getDigest(projectId: string, since?: string): Promise<ICloudProjectDigest>;
	listReceipts(projectId: string, options?: ICloudProjectReceiptsOptions): Promise<ICloudProjectsPage<ICloudProjectReceipt>>;
	/** Counts the open inbox items of the project. There is no route that is specific to them, so this reads the inbox summary. */
	getNeedsYouCount(projectId: string): Promise<number>;
	/** Marks the overview as looked at, which the next digest is relative to. */
	markLooked(projectId: string): Promise<void>;
	listArtifacts(projectId: string, page?: ICloudProjectsPageParams): Promise<ICloudProjectsPage<ICloudProjectArtifact>>;
	/** Downloads up to 8 MiB. A larger artifact fails with `content_too_large`. */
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

	async listReceipts(projectId: string, options: ICloudProjectReceiptsOptions = {}): Promise<ICloudProjectsPage<ICloudProjectReceipt>> {
		return parseCloudProjectReceiptPage(await this._api.get<unknown>(cloudProjectsPaths.projectReceipts(projectId, { kind: options.kind, limit: options.limit, cursor: options.cursor, order: 'desc' })));
	}

	async getNeedsYouCount(projectId: string): Promise<number> {
		return parseCloudProjectNeedsYou(await this._api.get<unknown>(cloudProjectsPaths.inbox()), projectId);
	}

	async markLooked(projectId: string): Promise<void> {
		await this._api.write(cloudProjectsPaths.projectLooked(projectId), {}, { method: 'PUT', idField: 'none' });
	}

	async listArtifacts(projectId: string, page: ICloudProjectsPageParams = {}): Promise<ICloudProjectsPage<ICloudProjectArtifact>> {
		return parseCloudProjectArtifactPage(await this._api.get<unknown>(cloudProjectsPaths.projectArtifacts(projectId, page)));
	}

	async downloadArtifact(artifact: Pick<ICloudProjectArtifact, 'tag' | 'name' | 'etag'>): Promise<ICloudProjectArtifactContent> {
		const { bytes, contentType } = await this._api.getBytes(cloudProjectsPaths.artifact(artifact.tag, artifact.name, artifact.etag), CLOUD_PROJECTS_MAX_ARTIFACT_BYTES);
		return createCloudProjectArtifactContent(bytes, contentType);
	}
}
