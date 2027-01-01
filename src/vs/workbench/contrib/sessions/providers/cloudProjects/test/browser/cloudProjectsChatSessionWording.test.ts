/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { URI } from '../../../../../../../base/common/uri.js';
import { CancellationToken } from '../../../../../../../base/common/cancellation.js';
import { runWithFakedTimers } from '../../../../../../../base/test/common/timeTravelScheduler.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { NullLogService } from '../../../../../../../platform/log/common/log.js';
import { IChatProgressResponseContent, Response as ChatResponse } from '../../../../../chat/common/model/chatModel.js';
import { IChatAgentRequest } from '../../../../../chat/common/participants/chatAgents.js';
import { CloudProjectsMockChatBackend } from '../../common/cloudProjectsChatMock.js';
import { ICloudProjectMessage } from '../../common/cloudProjects.js';
import { ICloudProjectChatSnapshot } from '../../common/cloudProjectsChat.js';
import { CloudProjectsOutbox } from '../../common/cloudProjectsOutbox.js';
import { createCloudProjectsQuestionPart } from '../../common/cloudProjectsChatHistory.js';
import { buildCloudProjectModelPicker, getCloudProjectModelChangeBlock } from '../../common/cloudProjectsModelPicker.js';
import { CloudProjectsCoordinatorChatSession, describeFailure } from '../../browser/cloudProjectsChatSession.js';

class NotStartedBackend extends CloudProjectsMockChatBackend {
	constructor(private readonly _parentSessionId: string | undefined, private readonly _hasSnapshot = true) {
		super();
	}

	override async getSnapshot(): Promise<ICloudProjectChatSnapshot | undefined> {
		if (!this._hasSnapshot) {
			return undefined;
		}
		return { session: { sessionId: 'session-a', status: 'not_started', messages: [], parentSessionId: this._parentSessionId }, history: {} };
	}
}

suite('Cloud Projects chat wording', () => {

	const store = ensureNoDisposablesAreLeakedInTestSuite();

	async function notStartedMessage(parentSessionId: string | undefined, isWorker?: () => boolean, hasSnapshot = true): Promise<string | undefined> {
		const backend = new NotStartedBackend(parentSessionId, hasSnapshot);
		const outbox = store.add(new CloudProjectsOutbox(backend, { load: () => [], save: () => { } }));
		const session = store.add(new CloudProjectsCoordinatorChatSession({
			sessionResource: URI.parse('cloud-projects:/session-a'),
			sessionId: 'session-a',
			participant: 'test',
			backend,
			outbox,
			isWorker,
			pickRecovery: async () => undefined,
			logService: new NullLogService(),
		}));
		await session.load();
		return session.historyStatus.get()?.message;
	}

	test('a worker that has not started is not called a coordinator', async () => {
		assert.deepStrictEqual({
			coordinator: await notStartedMessage(undefined),
			workerByParent: await notStartedMessage('coordinator-a'),
			coordinatorIgnoresOwnerFallback: await notStartedMessage(undefined, () => true),
			workerByOwnerWithoutSnapshot: await notStartedMessage(undefined, () => true, false),
		}, {
			coordinator: `The coordinator hasn't started yet. Sending a message starts it.`,
			workerByParent: `This worker hasn't started yet. Sending a message starts it.`,
			coordinatorIgnoresOwnerFallback: `The coordinator hasn't started yet. Sending a message starts it.`,
			workerByOwnerWithoutSnapshot: `This worker hasn't started yet. Sending a message starts it.`,
		});
	});

	test('a conversation first taken for a coordinator is named a worker once it is read', async () => {
		let hasSnapshot = false;
		const backend = new class extends CloudProjectsMockChatBackend {
			override async getSnapshot(sessionId: string): Promise<ICloudProjectChatSnapshot | undefined> {
				return hasSnapshot ? { session: { sessionId, status: 'idle', parentSessionId: 'coordinator-a', messages: [{ id: 'message-a', role: 'assistant', text: 'Done.', tools: [], parts: [{ kind: 'text', text: 'Done.' }], images: [] }] }, history: {} } : undefined;
			}
		};
		const session = store.add(new CloudProjectsCoordinatorChatSession({
			sessionResource: URI.parse('cloud-projects:/session-a'),
			sessionId: 'session-a',
			participant: 'coordinator',
			workerParticipant: 'worker',
			backend,
			outbox: store.add(new CloudProjectsOutbox(backend, { load: () => [], save: () => { } })),
			pickRecovery: async () => undefined,
			logService: new NullLogService(),
		}));
		const changes: boolean[] = [];
		store.add(session.onDidChangeIsWorker(() => changes.push(session.isWorker)));
		await session.load();
		const before = session.isWorker;
		hasSnapshot = true;
		await session.refresh();
		await session.refresh();

		assert.deepStrictEqual({ before, changes, participants: [...new Set(session.history.map(item => item.participant))] }, { before: false, changes: [true], participants: ['worker'] });
	});

	/** Sends a message and answers reads with each step in turn, long enough for a poll to see it. Needs faked timers. Returns the reply after every update while it streamed, and as recorded. */
	async function streamReply(steps: readonly (readonly ICloudProjectMessage[])[]) {
		const stepDuration = 10_000;
		let sentAt: number | undefined;
		const backend = new class extends CloudProjectsMockChatBackend {
			override async getSnapshot(sessionId: string): Promise<ICloudProjectChatSnapshot | undefined> {
				if (sentAt === undefined) {
					return { session: { sessionId, status: 'idle', messages: [] }, history: {} };
				}
				const step = Math.min(Math.floor((Date.now() - sentAt) / stepDuration), steps.length - 1);
				return { session: { sessionId, status: 'idle', activeTurnId: step < steps.length - 1 ? 'turn' : undefined, messages: steps[step] }, history: {} };
			}
			override async sendCommand(): Promise<void> { sentAt = Date.now(); }
		};
		const session = store.add(new CloudProjectsCoordinatorChatSession({
			sessionResource: URI.parse('cloud-projects:/session-a'),
			sessionId: 'session-a',
			participant: 'test',
			backend,
			outbox: store.add(new CloudProjectsOutbox(backend, { load: () => [], save: () => { } })),
			pickRecovery: async () => undefined,
			logService: new NullLogService(),
		}));
		await session.load();
		const read = (response: ChatResponse) => response.value.map(part => part.kind === 'markdownContent' ? part.content.value : part.kind);
		const response = store.add(new ChatResponse([]));
		const live: string[][] = [];
		const request: Partial<IChatAgentRequest> = { message: 'hello', variables: { variables: [] } };
		await session.send(request as IChatAgentRequest, parts => {
			parts.forEach(part => response.updateContent(part as IChatProgressResponseContent));
			live.push(read(response));
		}, CancellationToken.None);
		const recorded = store.add(new ChatResponse([]));
		session.history.forEach(item => item.type === 'response' && item.parts.forEach(part => recorded.updateContent(part as IChatProgressResponseContent)));
		return { live, recorded: read(recorded) };
	}

	const reply = (id: string, parts: ICloudProjectMessage['parts'], tools: ICloudProjectMessage['tools'] = []): ICloudProjectMessage => ({ id, role: 'assistant', text: parts.map(part => part.text ?? '').join(''), tools, parts, images: [] });
	const piece = (text: string) => ({ kind: 'text', text });

	test('a reply that streams in reads the same as once it is recorded, with a paragraph per message', () => runWithFakedTimers({}, async () => {
		const first = ['```js\nlet a', '```js\nlet a = 1;\n```\n- o', '```js\nlet a = 1;\n```\n- one\n- two'];
		const { live, recorded } = await streamReply([[first[0]], [first[1]], [first[2]], [first[2], 'Do'], [first[2], 'Done.']]
			.map(texts => texts.map((text, index) => reply(`message-${index}`, [piece(text)]))));

		const expected = [`${first[2]}\n\nDone.`];
		assert.deepStrictEqual({ live: live.at(-1), recorded }, { live: expected, recorded: expected });
	}));

	test('every piece of a message streams in once and in order, and the next message starts a paragraph', () => runWithFakedTimers({}, async () => {
		const one = [piece('```js\nlet a')];
		const two = [...one, piece(' = 1;\n```\n- o')];
		const three = [...one, piece(' = 1;\n```\n- one'), piece('\n- two')];
		assert.deepStrictEqual(await streamReply([[reply('a', one)], [reply('a', two)], [reply('a', three)], [reply('a', three), reply('b', [piece('Do'), piece('ne.')])]]), {
			live: [
				['```js\nlet a'],
				['```js\nlet a = 1;\n```\n- o'],
				['```js\nlet a = 1;\n```\n- one\n- two'],
				['```js\nlet a = 1;\n```\n- one\n- two\n\nDone.'],
			],
			recorded: ['```js\nlet a = 1;\n```\n- one\n- two\n\nDone.'],
		});
	}));

	test('pieces around a tool call stream in once and in order', () => runWithFakedTimers({}, async () => {
		const tool = { kind: 'tool', toolId: 't' };
		const running = [{ id: 't', name: 'view', status: 'running' }];
		const done = [{ id: 't', name: 'view', status: 'completed' }];
		const { live, recorded } = await streamReply([
			[reply('a', [piece('Look')])],
			[reply('a', [piece('Looking.'), tool], running)],
			[reply('a', [piece('Looking.'), tool, piece('Fou')], done)],
			[reply('a', [piece('Looking.'), tool, piece('Found'), piece(' it.')], done)],
		]);
		const withoutProgress = (values: readonly string[]) => values.filter(value => value !== 'progressMessage');
		assert.deepStrictEqual({ live: live.map(withoutProgress), recorded }, {
			live: [
				['Look'],
				['Looking.'],
				['Looking.', 'toolInvocationSerialized', 'Fou'],
				['Looking.', 'toolInvocationSerialized', 'Found it.'],
			],
			recorded: ['Looking.', 'toolInvocationSerialized', 'Found it.'],
		});
	}));

	test('text split into other pieces while it streams is not shown twice', () => runWithFakedTimers({}, async () => {
		const expected = ['One. Two. Three.'];
		const { live, recorded } = await streamReply([[reply('a', [piece('One. Two.')])], [reply('a', [piece('One.'), piece(' Two.'), piece(' Three.')])]]);
		assert.deepStrictEqual({ live, recorded }, { live: [['One. Two.'], expected], recorded: expected });
	}));

	test('send failures name the worker or the coordinator', () => {
		const kinds = [{ kind: 'turnActive' }, { kind: 'sessionNotReady' }, { kind: 'sessionStopped' }] as const;
		assert.deepStrictEqual({
			coordinator: kinds.map(failure => describeFailure(failure)),
			worker: kinds.map(failure => describeFailure(failure, true)),
		}, {
			coordinator: [
				'The coordinator is busy with a turn. Try again in a moment.',
				`The coordinator isn't ready yet, so your message has not been sent. It is sent again automatically for a few minutes; after that you can retry or edit it.`,
				'The coordinator has stopped. It needs a new worker before it can continue.',
			],
			worker: [
				'This worker is busy with a turn. Try again in a moment.',
				`This worker isn't ready yet, so your message has not been sent. It is sent again automatically for a few minutes; after that you can retry or edit it.`,
				`This worker has stopped, so it can't continue.`,
			],
		});
	});

	test('questions, model messages and pickers name the worker or the coordinator', () => {
		const input = { id: 'request-a', question: 'Proceed?', choices: [], allowFreeform: true };
		const selection = { current: { id: 'model-a', name: 'Model A' }, choices: [{ id: 'model-a', name: 'Model A' }] };
		const title = (isWorker: boolean) => (createCloudProjectsQuestionPart(input, isWorker) as { title: string }).title;
		const blocked = (isWorker: boolean) => getCloudProjectModelChangeBlock({ selection, sessionStatus: 'failed', writable: true, isWorker });
		const hover = (isWorker: boolean) => buildCloudProjectModelPicker({ selection, config: undefined, sessionStatus: 'idle', writable: true, isWorker })?.groups[0].description;
		assert.deepStrictEqual({
			title: [title(false), title(true)],
			blocked: [blocked(false), blocked(true)],
			hover: [hover(false), hover(true)],
		}, {
			title: ['Question from the coordinator', 'Question from the worker'],
			blocked: ['The model can only be changed while the coordinator is ready, idle or running.', 'The model can only be changed while the worker is ready, idle or running.'],
			hover: ['The model the coordinator uses for its next turns.', 'The model the worker uses for its next turns.'],
		});
	});
});
