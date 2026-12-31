/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { CancellationToken } from '../../../../../../../base/common/cancellation.js';
import { Event } from '../../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../../base/common/lifecycle.js';
import { upcastPartial } from '../../../../../../../base/test/common/mock.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { IConfigurationService } from '../../../../../../../platform/configuration/common/configuration.js';
import { TestConfigurationService } from '../../../../../../../platform/configuration/test/common/testConfigurationService.js';
import { TestInstantiationService } from '../../../../../../../platform/instantiation/test/common/instantiationServiceMock.js';
import { ILogService, NullLogService } from '../../../../../../../platform/log/common/log.js';
import { InMemoryStorageService, IStorageService } from '../../../../../../../platform/storage/common/storage.js';
import { IChatWidgetService } from '../../../../../chat/browser/chat.js';
import { IChatSessionsService } from '../../../../../chat/common/chatSessionsService.js';
import { IChatAgentService } from '../../../../../chat/common/participants/chatAgents.js';
import { MockChatSessionsService } from '../../../../../chat/test/common/mockChatSessionsService.js';
import { CLOUD_PROJECTS_ENABLED_SETTING, CLOUD_PROJECTS_USE_MOCK_SETTING } from '../../../../common/cloudProjectsConstants.js';
import { CloudProjectsChatContribution } from '../../browser/cloudProjectsChat.contribution.js';
import { ICloudProjectsService } from '../../browser/cloudProjectsService.js';
import { CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, getCloudProjectsCoordinatorResource } from '../../common/cloudProjectsChat.js';
import { ICloudProjectsDataProvider } from '../../common/cloudProjectsDataClient.js';
import { ICloudProjectsManagement } from '../../common/cloudProjectsManagement.js';
import { CloudProjectsModel } from '../../common/cloudProjectsModel.js';

suite('Cloud Projects chat contribution', () => {

	const store = ensureNoDisposablesAreLeakedInTestSuite();

	test('opening a worker without models keeps the model list while another open chat has models', async () => {
		const chatSessionsService = new MockChatSessionsService();
		const instantiationService = store.add(new TestInstantiationService());
		instantiationService.set(IConfigurationService, new TestConfigurationService({ [CLOUD_PROJECTS_ENABLED_SETTING]: true, [CLOUD_PROJECTS_USE_MOCK_SETTING]: true }));
		instantiationService.set(IChatSessionsService, chatSessionsService);
		instantiationService.set(IChatAgentService, upcastPartial<IChatAgentService>({ registerDynamicAgent: () => Disposable.None }));
		instantiationService.set(IStorageService, store.add(new InMemoryStorageService()));
		instantiationService.set(ILogService, new NullLogService());
		instantiationService.set(IChatWidgetService, upcastPartial<IChatWidgetService>({ getAllWidgets: () => [], onDidAddWidget: Event.None, onDidChangeWidgetVisibility: Event.None }));
		instantiationService.set(ICloudProjectsService, upcastPartial<ICloudProjectsService>({
			model: store.add(new CloudProjectsModel(() => upcastPartial<ICloudProjectsManagement>({}))),
			data: upcastPartial<ICloudProjectsDataProvider>({ getInboxSummary: async () => ({ projects: [] }) }),
			registerSendCheck: () => Disposable.None,
		}));
		store.add(instantiationService.createInstance(CloudProjectsChatContribution));

		// The sample data reports models for the coordinator only.
		const open = async (sessionId: string) => store.add(await chatSessionsService.getOrCreateChatSession(getCloudProjectsCoordinatorResource(sessionId), CancellationToken.None));
		const offersModels = () => !!chatSessionsService.getOptionGroupsForSessionType(CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE);

		const coordinator = await open('session-coordinator');
		const withCoordinator = offersModels();
		await open('session-review');
		const withWorkerBeside = offersModels();
		coordinator.dispose();
		await open('session-tests');

		assert.deepStrictEqual({ withCoordinator, withWorkerBeside, withWorkersOnly: offersModels() }, { withCoordinator: true, withWorkerBeside: true, withWorkersOnly: false });
	});
});
