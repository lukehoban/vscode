/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CLOUD_PROJECTS_REQUEST_CHANNEL } from '../../../../../../platform/cloudProjects/common/cloudProjectsRequestIpc.js';
import { InstantiationType, registerSingleton } from '../../../../../../platform/instantiation/common/extensions.js';
import { ISharedProcessService } from '../../../../../../platform/ipc/electron-browser/services.js';
import type { CloudProjectsFetch } from '../common/cloudProjectsApi.js';
import { createCloudProjectsFetch, ICloudProjectsRequestService } from '../common/cloudProjectsRequestService.js';

class NativeCloudProjectsRequestService implements ICloudProjectsRequestService {
	declare readonly _serviceBrand: undefined;

	readonly fetch: CloudProjectsFetch;

	constructor(@ISharedProcessService sharedProcessService: ISharedProcessService) {
		this.fetch = createCloudProjectsFetch(sharedProcessService.getChannel(CLOUD_PROJECTS_REQUEST_CHANNEL));
	}
}

registerSingleton(ICloudProjectsRequestService, NativeCloudProjectsRequestService, InstantiationType.Delayed);
