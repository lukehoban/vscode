/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { CancellationToken } from '../../../../../../../base/common/cancellation.js';
import { Emitter, Event } from '../../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../../base/common/lifecycle.js';
import { URI } from '../../../../../../../base/common/uri.js';
import { upcastPartial } from '../../../../../../../base/test/common/mock.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { IConfigurationService } from '../../../../../../../platform/configuration/common/configuration.js';
import { TestConfigurationService } from '../../../../../../../platform/configuration/test/common/testConfigurationService.js';
import { TestInstantiationService } from '../../../../../../../platform/instantiation/test/common/instantiationServiceMock.js';
import { ILogService, NullLogService } from '../../../../../../../platform/log/common/log.js';
import { INotificationService, NoOpNotification } from '../../../../../../../platform/notification/common/notification.js';
import { InMemoryStorageService, IStorageService, StorageScope, StorageTarget } from '../../../../../../../platform/storage/common/storage.js';
import { IChatWidget, IChatWidgetService } from '../../../../../chat/browser/chat.js';
import { IChatSession, IChatSessionsService } from '../../../../../chat/common/chatSessionsService.js';
import { IChatAgentService } from '../../../../../chat/common/participants/chatAgents.js';
import { MockChatSessionsService } from '../../../../../chat/test/common/mockChatSessionsService.js';
import { CLOUD_PROJECTS_ENABLED_SETTING, CLOUD_PROJECTS_USE_MOCK_SETTING } from '../../../../common/cloudProjectsConstants.js';
import { CloudProjectsChatContribution } from '../../browser/cloudProjectsChat.contribution.js';
import { ICloudProjectsService } from '../../browser/cloudProjectsService.js';
import { CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, CLOUD_PROJECTS_WORKER_AGENT_ID, getCloudProjectsCoordinatorResource } from '../../common/cloudProjectsChat.js';
import { ICloudProjectsDataProvider } from '../../common/cloudProjectsDataClient.js';
import { ICloudProjectsManagement } from '../../common/cloudProjectsManagement.js';
import { CloudProjectsModel } from '../../common/cloudProjectsModel.js';

suite('Cloud Projects chat contribution', () => {

	const store = ensureNoDisposablesAreLeakedInTestSuite();

	function createContribution({ widgets = [], undelivered = [] }: { widgets?: readonly IChatWidget[]; undelivered?: readonly string[] } = {}) {
		const chatSessionsService = new MockChatSessionsService();
		const warnings: string[] = [];
		const instantiationService = store.add(new TestInstantiationService());
		instantiationService.set(IConfigurationService, new TestConfigurationService({ [CLOUD_PROJECTS_ENABLED_SETTING]: true, [CLOUD_PROJECTS_USE_MOCK_SETTING]: true }));
		instantiationService.set(IChatSessionsService, chatSessionsService);
		instantiationService.set(IChatAgentService, upcastPartial<IChatAgentService>({ registerDynamicAgent: () => Disposable.None }));
		const storageService = store.add(new InMemoryStorageService());
		storageService.store('cloudProjects.outbox', JSON.stringify(undelivered.map(sessionId => ({ sessionId, commandId: `command-${sessionId}`, kind: 'prompt', payload: {}, createdAt: Date.now(), status: 'unknownOutcome' }))), StorageScope.PROFILE, StorageTarget.MACHINE);
		instantiationService.set(IStorageService, storageService);
		instantiationService.set(ILogService, new NullLogService());
		instantiationService.set(INotificationService, upcastPartial<INotificationService>({ notify: notification => { warnings.push(String(notification.message)); return new NoOpNotification(); } }));
		instantiationService.set(IChatWidgetService, upcastPartial<IChatWidgetService>({ getAllWidgets: () => widgets, onDidAddWidget: Event.None, onDidRemoveWidget: Event.None, onDidChangeWidgetVisibility: Event.None }));
		const model = store.add(new CloudProjectsModel(() => upcastPartial<ICloudProjectsManagement>({})));
		const sendCheck = { mayOpeningSend: (_sessionId: string) => false, changes: 0 };
		instantiationService.set(ICloudProjectsService, upcastPartial<ICloudProjectsService>({
			model,
			data: upcastPartial<ICloudProjectsDataProvider>({ getInboxSummary: async () => ({ projects: [] }) }),
			registerSendCheck: (check, onDidChange) => {
				sendCheck.mayOpeningSend = check;
				return onDidChange(() => sendCheck.changes++);
			},
		}));
		store.add(instantiationService.createInstance(CloudProjectsChatContribution));
		const open = async (sessionId: string) => store.add(await chatSessionsService.getOrCreateChatSession(getCloudProjectsCoordinatorResource(sessionId), CancellationToken.None));
		/** The pickers a chat input shows: it leaves out every group its own session has no value for. */
		const pickers = (session: IChatSession) => (chatSessionsService.getOptionGroupsForSessionType(CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE) ?? []).flatMap(group => {
			const current = chatSessionsService.getSessionOption(session.sessionResource, group.id) ?? session.options?.get(group.id);
			return current === undefined ? [] : [{ id: group.id, items: group.items.map(item => item.id), current }];
		});
		return { chatSessionsService, open, pickers, warnings, sendCheck };
	}

	test('a chat with undelivered messages may send until it is open, and changes are reported', async () => {
		const { open, sendCheck } = createContribution({ undelivered: ['session-coordinator'] });
		const before = { undelivered: sendCheck.mayOpeningSend('session-coordinator'), other: sendCheck.mayOpeningSend('session-review'), changes: sendCheck.changes };
		const chat = await open('session-coordinator');
		const opened = { undelivered: sendCheck.mayOpeningSend('session-coordinator'), reported: sendCheck.changes > 0 };
		const changes = sendCheck.changes;
		chat.dispose();
		assert.deepStrictEqual({ before, opened, closeReported: sendCheck.changes > changes }, { before: { undelivered: true, other: false, changes: 0 }, opened: { undelivered: false, reported: true }, closeReported: true });
	});

	// `session-coordinator` and `session-review` are the sample sessions with models.
	test('opening a worker without models keeps the model list while another open chat has models', async () => {
		const { chatSessionsService, open } = createContribution();
		const offersModels = () => !!chatSessionsService.getOptionGroupsForSessionType(CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE);

		const coordinator = await open('session-coordinator');
		const withCoordinator = offersModels();
		await open('session-tests');
		const withWorkerBeside = offersModels();
		coordinator.dispose();
		await open('session-other');

		assert.deepStrictEqual({ withCoordinator, withWorkerBeside, withWorkersOnly: offersModels() }, { withCoordinator: true, withWorkerBeside: true, withWorkersOnly: false });
	});

	test('chats open together each show their own models and current choice', async () => {
		const { open, pickers } = createContribution();
		const summarize = (session: IChatSession) => pickers(session).map(({ items, current }) => ({ items, current }));
		const coordinatorPickers = [{ items: ['auto', 'sample-model'], current: 'auto' }];
		const workerPickers = [{ items: ['worker-model', 'worker-model-small'], current: 'worker-model' }, { items: ['low', 'high'], current: 'low' }];

		const coordinator = await open('session-coordinator');
		const worker = await open('session-review');
		const together = [summarize(coordinator), summarize(worker)];
		coordinator.dispose();
		const workerAlone = summarize(worker);
		const reopened = summarize(await open('session-coordinator'));

		assert.deepStrictEqual({ together, workerAlone, reopened, workerBesideReopened: summarize(worker) }, {
			together: [coordinatorPickers, workerPickers],
			workerAlone: workerPickers,
			reopened: coordinatorPickers,
			workerBesideReopened: workerPickers,
		});
	});

	test('a widget is named after the worker or coordinator it shows', async () => {
		const locks: string[] = [];
		const viewModelChanged = store.add(new Emitter<{ previousSessionResource: URI | undefined; currentSessionResource: URI | undefined }>());
		const widget = {
			viewModel: undefined as { sessionResource: URI } | undefined,
			lockedAgentId: undefined as string | undefined,
			onDidChangeViewModel: viewModelChanged.event,
			lockToCodingAgent: (_name: string, displayName: string, agentId: string) => { widget.lockedAgentId = agentId; locks.push(displayName); },
			setInputPlaceholder: (placeholder: string) => { locks.push(placeholder); },
		};
		const { chatSessionsService, open } = createContribution({ widgets: [widget as unknown as IChatWidget] });
		const coordinator = await open('session-coordinator');
		const worker = await open('session-review');
		const show = (sessionResource: URI, hostLock?: string) => {
			widget.lockedAgentId = hostLock ?? widget.lockedAgentId;
			const previousSessionResource = widget.viewModel?.sessionResource;
			widget.viewModel = { sessionResource };
			viewModelChanged.fire({ previousSessionResource, currentSessionResource: sessionResource });
			return locks.splice(0);
		};
		const contribution = chatSessionsService.getChatSessionContribution(CLOUD_PROJECTS_WORKER_AGENT_ID);

		assert.deepStrictEqual({
			coordinator: show(coordinator.sessionResource, CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE),
			worker: show(worker.sessionResource),
			workerAgain: show(worker.sessionResource),
			coordinatorInTheSameWidget: show(coordinator.sessionResource),
			otherChat: show(URI.parse('other-chat:/a'), 'other-agent'),
			emptyChat: [contribution?.inputPlaceholder, contribution?.welcomeTitle, contribution?.welcomeMessage],
		}, {
			coordinator: [],
			worker: ['Project Worker', 'Chat with Project Worker'],
			workerAgain: [],
			coordinatorInTheSameWidget: ['Project Coordinator', 'Chat with Project Coordinator'],
			otherChat: [],
			emptyChat: ['Chat with Project Worker', 'Project Worker', 'Messages you send here go to this worker, not to the project coordinator.'],
		});
	});

	test('a refused choice returns only its own chat to the model the service reports', async () => {
		const { chatSessionsService, open, pickers, warnings } = createContribution();
		const coordinator = await open('session-coordinator');
		const worker = await open('session-review');

		chatSessionsService.setSessionOption(coordinator.sessionResource, pickers(coordinator)[0].id, 'restricted-model');

		assert.deepStrictEqual({ warnings, coordinator: pickers(coordinator)[0].current, worker: pickers(worker)[0].current }, {
			warnings: [`You can't change the model for this project.`],
			coordinator: 'auto',
			worker: 'worker-model',
		});
	});

	test('opening a chat whose model can\'t be changed says nothing until a different choice is made', async () => {
		const { chatSessionsService, open, pickers, warnings } = createContribution();
		const worker = await open('session-review');

		// The chat sessions service reports a conversation's own values as an options change when it opens.
		chatSessionsService.updateSessionOptions(worker.sessionResource, worker.options!);
		const afterOpening = [...warnings];
		chatSessionsService.setSessionOption(worker.sessionResource, pickers(worker)[1].id, 'high');

		assert.deepStrictEqual({ reported: worker.options!.size, afterOpening, afterChoosing: warnings.length }, { reported: 2, afterOpening: [], afterChoosing: 1 });
	});
});
