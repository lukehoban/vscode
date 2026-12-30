/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProjectMessage, ICloudProjectSession } from '../../common/cloudProjects.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { ICloudProjectsChatBackend, ICloudProjectsCommand, parseCloudProjectsModels } from '../../common/cloudProjectsChatApi.js';
import {
	canSendInCloudProjectsChatState,
	classifyCloudProjectsSendFailure,
	CloudProjectsCommandKind,
	deriveCloudProjectsChatState,
	getCloudProjectsStreamedDelta,
	groupCloudProjectMessagesIntoTurns,
	ICloudProjectChatSnapshot,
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

	test('reads the model catalog tolerantly', () => {
		assert.deepStrictEqual([
			parseCloudProjectsModels({ models: [{ id: 'a', displayName: 'Model A', description: 'd' }, { id: 'b' }, { name: 'no id' }, { id: 'a' }, 'c'] }),
			parseCloudProjectsModels(['x']),
			parseCloudProjectsModels({ models: 'nope' }),
		], [
			[{ id: 'a', name: 'Model A', description: 'd' }, { id: 'b', name: 'b', description: undefined }, { id: 'c', name: 'c', description: undefined }],
			[{ id: 'x', name: 'x', description: undefined }],
			[],
		]);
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
			const entry = await outbox.submit('s', CloudProjectsCommandKind.SendMessage, { text: 'hi' });
			assert.deepStrictEqual({ firstSaveStatus: saved[0][0].status, status: entry.status, sent: backend.sent.length }, { firstSaveStatus: 'sending', status: 'accepted', sent: 1 });
		});

		test('an unknown outcome is retried only by the user, with the same id and body', async () => {
			const backend = new Backend();
			backend.failures = [new CloudProjectsApiError('x', 'unknown_outcome', 503, true)];
			backend.receipt = 'unknown';
			const outbox = create(backend);
			const entry = await outbox.submit('s', CloudProjectsCommandKind.SendMessage, { text: 'hi' });
			assert.strictEqual(entry.status, 'unknownOutcome');
			assert.strictEqual(backend.sent.length, 1);
			await outbox.reconcile('s');
			assert.strictEqual(backend.sent.length, 1, 'reconciling must not resend');
			await outbox.retry(entry.commandId);
			assert.deepStrictEqual(backend.sent[1], backend.sent[0]);
		});

		test('a command that was in flight at shutdown has an unknown outcome on load', () => {
			const outbox = create(new Backend(), [], [{ sessionId: 's', commandId: 'c', kind: CloudProjectsCommandKind.Steer, payload: { text: 'x' }, createdAt: 1, status: 'sending' }]);
			assert.deepStrictEqual(outbox.getEntries('s').map(e => e.status), ['unknownOutcome']);
		});
	});
});
