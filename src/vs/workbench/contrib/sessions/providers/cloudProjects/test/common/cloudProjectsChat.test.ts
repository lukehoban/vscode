/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { runWithFakedTimers } from '../../../../../../../base/test/common/timeTravelScheduler.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { IChatProgressResponseContent, Response as ChatResponse } from '../../../../../chat/common/model/chatModel.js';
import { ICloudProjectMessage, ICloudProjectSession } from '../../common/cloudProjects.js';
import { CloudProjectsApiClient } from '../../common/cloudProjectsApi.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { CloudProjectsChatClient, ICloudProjectsChatBackend, ICloudProjectsCommand } from '../../common/cloudProjectsChatApi.js';
import {
	canSendInCloudProjectsChatState,
	classifyCloudProjectsSendFailure,
	CloudProjectsCommandKind,
	deriveCloudProjectsChatState,
	getCloudProjectsStreamedDelta,
	groupCloudProjectMessagesIntoTurns,
	ICloudProjectChatSnapshot,
	createCloudProjectsModelPayload,
	isCloudProjectModelPickable,
	parseCloudProjectModelConfig,
	parseCloudProjectModelSelection,
	mayCloudProjectsSendHaveBeenDelivered,
	shouldRestoreCloudProjectsDraft,
	mergeCloudProjectMessages,
	validateCloudProjectsAttachments,
} from '../../common/cloudProjectsChat.js';
import { createCloudProjectsHistory, getCloudProjectsToolProgress } from '../../common/cloudProjectsChatHistory.js';
import { presentCloudProjectsTranscript } from '../../common/cloudProjectsChatVisibility.js';
import { CloudProjectsOutbox, ICloudProjectsOutboxEntry } from '../../common/cloudProjectsOutbox.js';

function message(id: string, role: string, text: string, extra: Partial<ICloudProjectMessage> = {}): ICloudProjectMessage {
	return { id, role, text, tools: [], parts: [], images: [], ...extra };
}

function snapshot(status: string, extra: Partial<ICloudProjectChatSnapshot> = {}, session: Partial<ICloudProjectSession> = {}): ICloudProjectChatSnapshot {
	return { session: { id: 's', title: 't', status, messages: [message('m1', 'user', 'hi')], ...session } as ICloudProjectSession, history: {}, ...extra };
}

suite('Cloud Projects chat', () => {

	const store = ensureNoDisposablesAreLeakedInTestSuite();

	test('only a definite refusal may put the draft back in the input', () => {
		assert.deepStrictEqual({
			unknown: mayCloudProjectsSendHaveBeenDelivered({ kind: 'unknownOutcome' }),
			notReady: mayCloudProjectsSendHaveBeenDelivered({ kind: 'sessionNotReady' }),
			refused: mayCloudProjectsSendHaveBeenDelivered({ kind: 'rejected', code: 'queue_full', message: 'x' }),
			archived: mayCloudProjectsSendHaveBeenDelivered({ kind: 'archived' }),
		}, { unknown: true, notReady: true, refused: false, archived: false });
	});

	test('an accepted send never restores the draft, even if following it fails', () => {
		assert.deepStrictEqual({
			refusal: shouldRestoreCloudProjectsDraft(true, false, false),
			acceptedThenFailed: shouldRestoreCloudProjectsDraft(true, true, false),
			unknownOutcome: shouldRestoreCloudProjectsDraft(true, mayCloudProjectsSendHaveBeenDelivered({ kind: 'unknownOutcome' }), false),
			answeredConfirmation: shouldRestoreCloudProjectsDraft(true, false, true),
			success: shouldRestoreCloudProjectsDraft(false, false, false),
		}, { refusal: true, acceptedThenFailed: false, unknownOutcome: false, answeredConfirmation: false, success: false });
	});

	test('derives the state the chat presents', () => {
		const derive = (input: Parameters<typeof deriveCloudProjectsChatState>[0]) => deriveCloudProjectsChatState(input).kind;
		assert.deepStrictEqual({
			signedOut: derive({ coordinatorSessionId: 's', loadError: new CloudProjectsApiError('x', 'not_signed_in', undefined, false) }),
			gone: derive({ coordinatorSessionId: 's', loadError: new CloudProjectsApiError('x', 'not_found', 404, false) }),
			stopped: derive({ coordinatorSessionId: 's', projectStopped: true, snapshot: snapshot('idle') }),
			archived: derive({ coordinatorSessionId: 's', snapshot: snapshot('archived') }),
			held: derive({ coordinatorSessionId: 's', hold: { resetAt: 'later' }, snapshot: snapshot('idle') }),
			failed: derive({ coordinatorSessionId: 's', snapshot: snapshot('failed') }),
			permission: derive({ coordinatorSessionId: 's', snapshot: snapshot('idle', { pendingPermission: { id: 'p', title: 'Run' } as never }) }),
			working: derive({ coordinatorSessionId: 's', snapshot: snapshot('idle', {}, { activeTurnId: 'turn' }) }),
			ready: derive({ coordinatorSessionId: 's', snapshot: snapshot('idle') }),
		}, {
			signedOut: 'signedOut', gone: 'unavailable', stopped: 'projectStopped', archived: 'archived', held: 'held',
			failed: 'failed', permission: 'waitingForPermission', working: 'working', ready: 'ready',
		});
		assert.deepStrictEqual(
			[{ kind: 'archived' }, { kind: 'failed' }, { kind: 'held' }, { kind: 'working' }].map(state => canSendInCloudProjectsChatState(state as never)),
			[false, false, false, true]);
	});

	test('merges older pages without duplicating and lets newer content win', () => {
		const merged = mergeCloudProjectMessages([message('a', 'user', 'old a'), message('b', 'assistant', 'old b')], [message('b', 'assistant', 'new b'), message('c', 'user', 'c')]);
		assert.deepStrictEqual(merged.map(m => `${m.id}:${m.text}`), ['a:old a', 'b:new b', 'c:c']);
	});

	test('classifies failures: unknown outcomes are not rejections', () => {
		assert.deepStrictEqual([
			classifyCloudProjectsSendFailure(new CloudProjectsApiError('x', 'unknown_outcome', 503, true)).kind,
			classifyCloudProjectsSendFailure(new CloudProjectsApiError('x', 'turn_active', 409, false)).kind,
			classifyCloudProjectsSendFailure(new CloudProjectsApiError('x', 'session_not_ready', 409, false)).kind,
		], ['unknownOutcome', 'turnActive', 'sessionNotReady']);
	});

	test('limits attachments to four images and 5 MiB', () => {
		assert.deepStrictEqual([
			validateCloudProjectsAttachments([1, 1, 1, 1]),
			validateCloudProjectsAttachments([1, 1, 1, 1, 1]),
			validateCloudProjectsAttachments([3 * 1024 * 1024, 3 * 1024 * 1024]),
		], [undefined, 'tooMany', 'tooLarge']);
	});

	test('groups messages into turns and skips quiet ones', () => {
		const turns = groupCloudProjectMessagesIntoTurns([
			message('u', 'user', 'question'),
			message('q', 'assistant', 'hidden', { quiet: true }),
			message('a', 'assistant', 'answer'),
		], false);
		assert.strictEqual(turns.length, 1);
		assert.deepStrictEqual(turns[0].response.map(part => part.kind === 'text' ? part.text : part.kind), ['answer']);
	});

	test('streams only the appended text and reports rewrites', () => {
		assert.deepStrictEqual([
			getCloudProjectsStreamedDelta('Hel', 'Hello'),
			getCloudProjectsStreamedDelta('Hello', 'Help'),
		], [{ delta: 'lo', rewritten: false }, { delta: 'Help', rewritten: true }]);
	});

	test('reads the model selection tolerantly and applies the pickable rule', () => {
		const selection = parseCloudProjectModelSelection({
			current: { id: 'a', name: 'Model A' },
			choices: [
				{ id: 'a', name: 'Model A' },
				{ id: 'b' },
				{ id: 'c', unavailableReason: 'no' },
				{ id: 'd', selectable: false },
				{ id: 'e', policy: { state: 'disabled' } },
				{ id: 'f', policy: { state: 'enabled' } },
				{ id: 'g', policy: { state: 'something_new' } },
				{ name: 'no id' },
			],
		})!;
		assert.deepStrictEqual({
			current: selection.current,
			pickable: selection.choices.filter(isCloudProjectModelPickable).map(choice => choice.id),
			nullList: parseCloudProjectModelSelection({ choices: null })?.choices,
			missing: parseCloudProjectModelSelection(undefined),
		}, { current: { id: 'a', name: 'Model A' }, pickable: ['a', 'b', 'f'], nullList: [], missing: undefined });
	});

	test('reads the model config and builds model command payloads', () => {
		const config = parseCloudProjectModelConfig({
			current: { reasoningEffort: 'high', contextTier: 'standard' },
			options: [{ modelIds: ['m'], reasoningEffort: { values: ['low', 'high'], labels: { low: 'Low' }, default: 'low' } }, { modelIds: null }],
		});
		assert.deepStrictEqual({
			config,
			plain: createCloudProjectsModelPayload('m', { reasoningEffort: 'low', autoTier: 'x' }),
			auto: createCloudProjectsModelPayload('auto', { autoTier: 'fast' }),
		}, {
			config: { current: { reasoningEffort: 'high', contextTier: 'standard' }, options: [{ modelIds: ['m'], reasoningEffort: { values: ['low', 'high'], labels: { low: 'Low' }, default: 'low' }, contextTier: undefined }] },
			plain: { modelId: 'm', reasoningEffort: 'low' },
			auto: { modelId: 'auto', autoTier: 'fast' },
		});
	});

	test('recovery and model commands use the contract endpoints and resend identically after a lost answer', async () => {
		const requests: { url: string; body: unknown }[] = [];
		let failNext = true;
		const api = new CloudProjectsApiClient(async () => 't', async (input, init) => {
			requests.push({ url: String(input).replace('https://api.github.com/takeoff/api/v1/', ''), body: JSON.parse(String(init?.body)) });
			if (failNext && requests.length === 4) {
				failNext = false;
				throw new TypeError('network');
			}
			return new Response('{}', { status: 200 });
		});
		const client = new CloudProjectsChatClient(api);
		await client.runRecovery('s', 'reconnect');
		await client.runRecovery('s', 'fresh');
		await client.runRecovery('s', 'replacement');
		await client.sendCommand('s', { commandId: 'm1', kind: CloudProjectsCommandKind.SetModel, payload: createCloudProjectsModelPayload('x') });
		const ids = requests.map(request => (request.body as { commandId: string }).commandId);
		assert.deepStrictEqual({
			shape: requests.map(request => [request.url, { ...request.body as object, commandId: undefined }]),
			uniqueIds: new Set(ids.slice(0, 3)).size,
			resent: requests[3].body === undefined ? undefined : JSON.stringify(requests[3].body) === JSON.stringify(requests[4].body),
		}, {
			shape: [
				['sessions/s/reconnect', { commandId: undefined }],
				['sessions/s/reconnect', { commandId: undefined, fresh: true }],
				['sessions/s/replacement', { commandId: undefined, confirmed: true }],
				['sessions/s/commands', { commandId: undefined, kind: 'model', payload: { modelId: 'x' } }],
				['sessions/s/commands', { commandId: undefined, kind: 'model', payload: { modelId: 'x' } }],
			],
			uniqueIds: 3,
			resent: true,
		});
	});

	test('maps the model and session refusals and treats unknown codes generically', () => {
		const kind = (code: string, status: number) => classifyCloudProjectsSendFailure(new CloudProjectsApiError('x', code, status, false)).kind;
		assert.deepStrictEqual([
			kind('model_unavailable', 409), kind('model_config_unavailable', 409), kind('session_archived', 409), kind('session_stopped', 409), kind('bridge_only_code', 409),
		], ['modelUnavailable', 'modelConfigUnavailable', 'archived', 'sessionStopped', 'rejected']);
	});

	test('running tool calls update in place and finish as a card', () => {
		const shown = new Map<string, string>();
		const tool = (status: string, progressMessage?: string) => ({ id: 't', name: 'Search', status, progressMessage });
		const kinds = (status: string, progressMessage?: string) => getCloudProjectsToolProgress(shown, tool(status, progressMessage)).map(p => p.kind === 'progressMessage' ? `${p.kind}${p.remove ? ':remove' : ''}:${p.id}` : p.kind);
		assert.deepStrictEqual([
			kinds('running', 'Searching'),
			kinds('running', 'Searching'),
			kinds('running', 'Reading'),
			kinds('completed'),
			kinds('completed'),
		], [
			['progressMessage:tool:t'],
			[],
			['progressMessage:tool:t'],
			['progressMessage:remove:tool:t', 'toolInvocationSerialized'],
			[],
		]);
	});

	suite('outbox', () => {

		class Backend implements Partial<ICloudProjectsChatBackend> {
			readonly sent: ICloudProjectsCommand[] = [];
			failures: Error[] = [];
			receipt: 'accepted' | 'delivered' | 'rejected' | 'unknown' | 'notFound' = 'delivered';
			async sendCommand(_sessionId: string, command: ICloudProjectsCommand): Promise<void> {
				this.sent.push(command);
				const failure = this.failures.shift();
				if (failure) {
					throw failure;
				}
			}
			async getCommandReceipt(commandId: string) {
				return { commandId, status: this.receipt };
			}
		}

		function create(backend: Backend, saved: ICloudProjectsOutboxEntry[][] = [], initial: ICloudProjectsOutboxEntry[] = []) {
			return store.add(new CloudProjectsOutbox(backend as unknown as ICloudProjectsChatBackend, { load: () => initial, save: entries => { saved.push([...entries]); } }));
		}

		test('stores a command before sending it', async () => {
			const backend = new Backend();
			const saved: ICloudProjectsOutboxEntry[][] = [];
			const outbox = create(backend, saved);
			const entry = await outbox.submit('s', CloudProjectsCommandKind.Send, { text: 'hi' });
			assert.deepStrictEqual({ firstSaveStatus: saved[0][0].status, status: entry.status, sent: backend.sent.length }, { firstSaveStatus: 'sending', status: 'accepted', sent: 1 });
		});

		test('an unknown outcome is retried only by the user, with the same id and body', async () => {
			const backend = new Backend();
			backend.failures = [new CloudProjectsApiError('x', 'unknown_outcome', 503, true)];
			backend.receipt = 'unknown';
			const outbox = create(backend);
			const entry = await outbox.submit('s', CloudProjectsCommandKind.Send, { text: 'hi' });
			assert.strictEqual(entry.status, 'unknownOutcome');
			assert.strictEqual(backend.sent.length, 1);
			await outbox.reconcile('s');
			assert.strictEqual(backend.sent.length, 1, 'reconciling must not resend');
			await outbox.retry(entry.commandId);
			assert.deepStrictEqual(backend.sent[1], backend.sent[0]);
		});

		test('a command that was in flight at shutdown has an unknown outcome on load', () => {
			const outbox = create(new Backend(), [], [{ sessionId: 's', commandId: 'c', kind: CloudProjectsCommandKind.Send, payload: { text: 'x' }, createdAt: 1, status: 'sending' }]);
			assert.deepStrictEqual(outbox.getEntries('s').map(e => e.status), ['unknownOutcome']);
		});

		test('a session has undelivered messages until they are delivered or given up', () => {
			const statuses = ['queued', 'sending', 'unknownOutcome', 'retrying', 'accepted', 'delivered', 'failed', 'abandoned'] as const;
			const outbox = create(new Backend(), [], statuses.map(status => ({ sessionId: status, commandId: status, kind: CloudProjectsCommandKind.Send, payload: { text: 'x' }, createdAt: 1, status })));
			assert.deepStrictEqual([...statuses, 'other'].filter(sessionId => outbox.hasUndelivered(sessionId)), ['queued', 'sending', 'unknownOutcome', 'retrying', 'accepted']);
		});

		test('an unknown outcome is resent with the same id only when the receipt says it never arrived, and is abandoned after 10 minutes', () => runWithFakedTimers({ useFakeTimers: true }, async () => {
			const backend = new Backend();
			backend.failures = [new CloudProjectsApiError('x', 'unknown_outcome', 503, true)];
			backend.receipt = 'unknown';
			let now = 0;
			const outbox = store.add(new CloudProjectsOutbox(backend as unknown as ICloudProjectsChatBackend, { load: () => [], save: () => { } }, () => now));
			const entry = await outbox.submit('s', CloudProjectsCommandKind.Send, { text: 'hi' });
			now = 11 * 60 * 1000;
			await new Promise<void>(resolve => setTimeout(resolve, 5_000));
			assert.deepStrictEqual({ status: outbox.getEntries('s')[0].status, sent: backend.sent.length }, { status: 'abandoned', sent: 1 });

			const second = new Backend();
			second.failures = [new CloudProjectsApiError('x', 'unknown_outcome', 503, true)];
			second.receipt = 'notFound';
			const other = store.add(new CloudProjectsOutbox(second as unknown as ICloudProjectsChatBackend, { load: () => [], save: () => { } }));
			const sent = await other.submit('s', CloudProjectsCommandKind.Send, { text: 'hi' });
			await new Promise<void>(resolve => setTimeout(resolve, 5_000));
			assert.deepStrictEqual({ resent: second.sent.length, sameId: second.sent[1]?.commandId === sent.commandId, sameBody: JSON.stringify(second.sent[1]) === JSON.stringify(second.sent[0]), first: entry.commandId.length > 0 }, { resent: 2, sameId: true, sameBody: true, first: true });
		}));

		test('an accepted command is followed up on until its receipt says delivered', () => runWithFakedTimers({ useFakeTimers: true }, async () => {
			const backend = new Backend();
			backend.receipt = 'accepted';
			const outbox = create(backend);
			await outbox.submit('s', CloudProjectsCommandKind.Send, { text: 'hi' });
			await new Promise<void>(resolve => setTimeout(resolve, 5_000));
			const afterFirst = outbox.getEntries('s')[0].status;
			backend.receipt = 'delivered';
			await new Promise<void>(resolve => setTimeout(resolve, 10_000));
			assert.deepStrictEqual({ afterFirst, status: outbox.getEntries('s')[0].status }, { afterFirst: 'accepted', status: 'delivered' });
		}));

		test('session_not_ready is resent under a new id with backoff and fails after 5 minutes, but a cancel or model change is not repeated', () => runWithFakedTimers({ useFakeTimers: true }, async () => {
			const backend = new Backend();
			backend.failures = [new CloudProjectsApiError('x', 'session_not_ready', 409, false)];
			let now = 0;
			const outbox = store.add(new CloudProjectsOutbox(backend as unknown as ICloudProjectsChatBackend, { load: () => [], save: () => { } }, () => now));
			const first = await outbox.submit('s', CloudProjectsCommandKind.Send, { text: 'hi' });
			await new Promise<void>(resolve => setTimeout(resolve, 3_000));
			const resent = backend.sent[1];

			const stuck = new Backend();
			stuck.failures = Array.from({ length: 20 }, () => new CloudProjectsApiError('x', 'session_not_ready', 409, false));
			let later = 0;
			const stuckOutbox = store.add(new CloudProjectsOutbox(stuck as unknown as ICloudProjectsChatBackend, { load: () => [], save: () => { } }, () => later));
			await stuckOutbox.submit('s', CloudProjectsCommandKind.Send, { text: 'hi' });
			later = 5 * 60 * 1000;
			await new Promise<void>(resolve => setTimeout(resolve, 130_000));

			const model = new Backend();
			model.failures = [new CloudProjectsApiError('x', 'session_not_ready', 409, false), new CloudProjectsApiError('x', 'session_not_ready', 409, false)];
			const modelOutbox = store.add(new CloudProjectsOutbox(model as unknown as ICloudProjectsChatBackend, { load: () => [], save: () => { } }));
			await modelOutbox.submit('s', CloudProjectsCommandKind.SetModel, { modelId: 'm' });
			await modelOutbox.submit('c', CloudProjectsCommandKind.Cancel, { turnId: 't' });
			await new Promise<void>(resolve => setTimeout(resolve, 130_000));
			now = 0;
			assert.deepStrictEqual({
				newId: resent?.commandId !== first.commandId && !!resent,
				sameBody: JSON.stringify(resent?.payload) === JSON.stringify(first.payload),
				stuck: stuckOutbox.getEntries('s')[0].status,
				modelStatuses: [modelOutbox.getEntries('s')[0].status, modelOutbox.getEntries('c')[0].status],
				modelSends: model.sent.length,
			}, { newId: true, sameBody: true, stuck: 'failed', modelStatuses: ['failed', 'failed'], modelSends: 2 });
		}));

		test('messages go out one at a time in order, while answers and cancels pass a waiting message', async () => {
			const backend = new Backend();
			backend.failures = [new CloudProjectsApiError('x', 'unknown_outcome', 503, true)];
			backend.receipt = 'unknown';
			const outbox = create(backend);
			await outbox.submit('s', CloudProjectsCommandKind.Send, { text: 'one' });
			const queued = await outbox.submit('s', CloudProjectsCommandKind.Send, { text: 'two' });
			await outbox.submit('s', CloudProjectsCommandKind.Input, { requestId: 'q', answer: 'a' });
			await outbox.submit('s', CloudProjectsCommandKind.Cancel, { turnId: 't' });
			assert.deepStrictEqual({ queued: queued.status, kinds: backend.sent.map(c => c.kind) }, { queued: 'queued', kinds: ['send', 'input', 'cancel'] });
		});

		test('a rejection reported with a receipt is not retried', async () => {
			const backend = new Backend();
			backend.failures = [new CloudProjectsApiError('Too many', 'queue_full', 200, false)];
			const outbox = create(backend);
			const entry = await outbox.submit('s', CloudProjectsCommandKind.Send, { text: 'hi' });
			assert.deepStrictEqual({ status: entry.status, sent: backend.sent.length }, { status: 'failed', sent: 1 });
		});
	});

	suite('replies without a visible request', () => {
		const history = (messages: ICloudProjectMessage[], hasActiveTurn = false, isStartOfHistory = false) =>
			createCloudProjectsHistory(groupCloudProjectMessagesIntoTurns(presentCloudProjectsTranscript(messages, { isStartOfHistory }), hasActiveTurn), { participant: 'p' })
				.map(item => item.type === 'request' ? `request ${item.id}:${JSON.stringify(item.prompt)}${item.isRequestHidden ? ' hidden' : ''}` : `response ${item.parts.length}`);

		test('a page whose user messages are all hidden still has requests for its replies', () => {
			assert.deepStrictEqual(history([
				message('h1', 'user', 'secret one', { quiet: true }),
				message('a1', 'assistant', 'first', { parts: [{ kind: 'text', text: 'first' }] }),
				message('h2', 'user', 'secret two', { quiet: true }),
				message('a2', 'assistant', 'second', { parts: [{ kind: 'text', text: 'second' }] }),
			]), ['request h1:"" hidden', 'response 1', 'request h2:"" hidden', 'response 1']);
		});

		test('replies before the first visible message get a hidden request of their own', () => {
			assert.deepStrictEqual(history([
				message('a0', 'assistant', 'early', { parts: [{ kind: 'text', text: 'early' }] }),
				message('u1', 'user', 'hello'),
				message('a1', 'assistant', 'hi', { parts: [{ kind: 'text', text: 'hi' }] }),
			]), ['request a0:"" hidden', 'response 1', 'request u1:"hello"', 'response 1']);
		});

		test('a hidden message in the middle starts its own turn and does not join the previous reply', () => {
			assert.deepStrictEqual(history([
				message('u1', 'user', 'hello'),
				message('a1', 'assistant', 'hi', { parts: [{ kind: 'text', text: 'hi' }] }),
				message('h1', 'user', 'secret', { quiet: true }),
				message('a2', 'assistant', 'woke', { parts: [{ kind: 'text', text: 'woke' }] }),
			]), ['request u1:"hello"', 'response 1', 'request h1:"" hidden', 'response 1']);
		});

		test('tool rows after a run of hidden messages join the next reply, and replies with nothing to read add no row', () => {
			const hidden = (id: string) => message(id, 'user', 'secret', { quiet: true });
			const tool = (id: string, name = 'view') => message(id, 'assistant', '', { tools: [{ id, name, status: 'completed' }] });
			const rows = (messages: ICloudProjectMessage[]) => groupCloudProjectMessagesIntoTurns(messages, false)
				.map(turn => `${turn.id}: ${turn.response.map(part => part.kind === 'text' ? JSON.stringify(part.text) : part.kind === 'tool' ? part.tool.id : part.kind).join(' ')}`);
			assert.deepStrictEqual({
				joined: rows([
					message('u1', 'user', 'hello'), tool('t0'),
					hidden('h1'), tool('t1'), hidden('h2'), message('blank', 'assistant', '\n'), hidden('h3'), tool('t2'), message('a1', 'assistant', 'done'),
					hidden('h4'), tool('t3'), message('blank2', 'assistant', '\n\n'), message('u2', 'user', 'thanks'),
				]),
				cardsKeepTheirTurn: rows([hidden('h1'), tool('t1', 'project_memory_set'), hidden('h2'), message('a1', 'assistant', 'done')]),
				separatorsStay: rows([message('a1', 'assistant', '', { parts: [{ kind: 'text', text: 'one' }, { kind: 'text', text: '\n\n' }, { kind: 'text', text: 'two' }] })]),
			}, {
				joined: ['u1: t0', 'h1: t1 t2 "done"', 'h4: t3', 'u2: '],
				cardsKeepTheirTurn: ['h1: t1', 'h2: "done"'],
				separatorsStay: ['a1: "one" "\\n\\n" "two"'],
			});
		});

		test('messages in a row read as separate paragraphs, while the pieces of one message join as they are', () => {
			const texts = (...values: string[]) => ({ parts: values.map(text => ({ kind: 'text', text })) });
			const shown = (messages: ICloudProjectMessage[]) => createCloudProjectsHistory(groupCloudProjectMessagesIntoTurns([message('u1', 'user', 'hello'), ...messages], false), { participant: 'p' })
				.flatMap(item => {
					if (item.type === 'request') {
						return [];
					}
					const response = new ChatResponse([]);
					item.parts.forEach(part => response.updateContent(part as IChatProgressResponseContent));
					const values = response.value.map(part => part.kind === 'markdownContent' ? part.content.value : part.kind);
					response.dispose();
					return values;
				});
			const image = { contentType: 'image/png', data: 'AAAA' };
			assert.deepStrictEqual({
				messages: shown([message('a1', 'assistant', 'One.'), message('a2', 'assistant', 'Two.')]),
				pieces: shown([message('a1', 'assistant', '', texts('```js\nlet a', ' = 1;\n```\n- o', 'ne\n- two')), message('a2', 'assistant', '', texts('Do', 'ne.'))]),
				hiddenToolBetween: shown([message('a1', 'assistant', 'One.'), message('t', 'assistant', '', { tools: [{ id: 't', name: 'project_memory_get', status: 'completed' }] }), message('a2', 'assistant', 'Two.')]),
				toolBetween: shown([message('a1', 'assistant', 'One.'), message('t', 'assistant', '', { tools: [{ id: 't', name: 'view', status: 'completed' }] }), message('a2', 'assistant', 'Two.')]),
				images: shown([message('a1', 'assistant', 'One.'), message('a2', 'assistant', '', { images: [image] }), message('a3', 'assistant', 'Two.')]),
			}, {
				messages: ['One.\n\nTwo.'],
				pieces: ['```js\nlet a = 1;\n```\n- one\n- two\n\nDone.'],
				hiddenToolBetween: ['One.\n\nTwo.'],
				toolBetween: ['One.', 'toolInvocationSerialized', 'Two.'],
				images: ['One.\n\n![](data:image/png;base64,AAAA)\n\nTwo.'],
			});
		});

		test('a hidden message with no replies adds nothing, and ids stay the same when older messages load', () => {
			const newest = [
				message('h2', 'user', 'secret', { quiet: true }),
				message('a2', 'assistant', 'woke', { parts: [{ kind: 'text', text: 'woke' }] }),
				message('h3', 'user', 'again', { quiet: true }),
			];
			const older = [message('u1', 'user', 'hello'), message('a1', 'assistant', 'hi', { parts: [{ kind: 'text', text: 'hi' }] })];
			assert.deepStrictEqual({
				newest: history(newest),
				all: history([...older, ...newest]),
			}, {
				newest: ['request h2:"" hidden', 'response 1'],
				all: ['request u1:"hello"', 'response 1', 'request h2:"" hidden', 'response 1'],
			});
		});
	});
});
