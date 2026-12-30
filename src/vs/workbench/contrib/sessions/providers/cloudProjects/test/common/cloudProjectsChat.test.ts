/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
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
	mergeCloudProjectMessages,
	validateCloudProjectsAttachments,
} from '../../common/cloudProjectsChat.js';
import { getCloudProjectsToolProgress } from '../../common/cloudProjectsChatHistory.js';
import { CloudProjectsOutbox, ICloudProjectsOutboxEntry } from '../../common/cloudProjectsOutbox.js';

function message(id: string, role: string, text: string, extra: Partial<ICloudProjectMessage> = {}): ICloudProjectMessage {
	return { id, role, text, tools: [], parts: [], images: [], ...extra };
}

function snapshot(status: string, extra: Partial<ICloudProjectChatSnapshot> = {}, session: Partial<ICloudProjectSession> = {}): ICloudProjectChatSnapshot {
	return { session: { id: 's', title: 't', status, messages: [message('m1', 'user', 'hi')], ...session } as ICloudProjectSession, history: {}, ...extra };
}

suite('Cloud Projects chat', () => {

	const store = ensureNoDisposablesAreLeakedInTestSuite();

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
			receipt: 'accepted' | 'delivered' | 'rejected' | 'unknown' = 'delivered';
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
	});
});
