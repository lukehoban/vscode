/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { hasKey } from '../../../../../../../base/common/types.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { presentCloudProjectsMessages } from '../../common/cloudProjectsChatVisibility.js';
import { CloudProjectsCommandKind, deriveCloudProjectsChatState } from '../../common/cloudProjectsChat.js';
import { CloudProjectsOutbox, type ICloudProjectsOutboxEntry } from '../../common/cloudProjectsOutbox.js';
import { createCloudProjectCreatePlan, getCloudProjectNameFromMessage, runCloudProjectCreate, validateCloudProjectName, type ICloudProjectCreatePlan, type ICloudProjectCreateSteps } from '../../common/cloudProjectsCreateFlow.js';
import { CloudProjectsMockManagement } from '../../common/cloudProjectsManagement.js';
import { CloudProjectRepositoryAddProblem, getCloudProjectRepositoryAddProblem } from '../../common/cloudProjectsRepositoryRules.js';
import { getCloudProjectActionAvailability } from '../../common/cloudProjectsModel.js';
import { CloudProjectsMockSharedClient, CloudProjectsSharedChatBackend, parseCloudProjectsSharedEvents, type CloudProjectsSharedEventsQuery, type ICloudProjectsSharedClient } from '../../common/cloudProjectsShared.js';

const unknownOutcome = () => new CloudProjectsApiError('unknown', 'unknown_outcome', undefined, true);

suite('Cloud Projects create flow', () => {
	test('the repository selection of a new project follows the one-owner and 50-repository rules, and may be empty', () => {
		const repository = (id: string, owner = 'acme') => ({ repositoryId: id, fullName: `${owner}/${id}` });
		const many = Array.from({ length: 51 }, (_, i) => repository(`r${i}`));
		assert.deepStrictEqual([
			getCloudProjectRepositoryAddProblem([], []),
			getCloudProjectRepositoryAddProblem([], many.slice(0, 50)),
			getCloudProjectRepositoryAddProblem([], many),
			getCloudProjectRepositoryAddProblem([], [repository('a'), repository('b', 'other')]),
		], [undefined, undefined, CloudProjectRepositoryAddProblem.TooMany, CloudProjectRepositoryAddProblem.MixedOwners]);
	});

	test('a project is named after the first line of its first message, or else numbered', () => {
		assert.deepStrictEqual([
			getCloudProjectNameFromMessage('\n  Plan the release \nand more', [], 100),
			getCloudProjectNameFromMessage('abcdefghij', [], 4),
			getCloudProjectNameFromMessage('', [], 100),
			getCloudProjectNameFromMessage(' \n\t\n', ['New project'], 100),
			getCloudProjectNameFromMessage('\u0007', ['new project', 'New project 2'], 100),
		], ['Plan the release', 'abcd', 'New project', 'New project 2', 'New project 3']);
	});

	test('a pending plan saved without a first message still runs to the end', async () => {
		const { steps, storage, saved } = setup();
		const legacy = createCloudProjectCreatePlan({ name: 'Old', repositoryIds: [] });
		const outcome = await runCloudProjectCreate(JSON.parse(JSON.stringify(legacy)), steps, storage);
		assert.deepStrictEqual({ kind: outcome.kind, remaining: saved() }, { kind: 'done', remaining: undefined });
	});

	ensureNoDisposablesAreLeakedInTestSuite();

	type Step = 'create' | 'autonomy' | 'send';

	function setup(failures: Partial<Record<Step, number>> = {}, options: { coordinator?: boolean; acceptedBeforeLoss?: boolean } = {}) {
		const calls: string[] = [];
		const bodies: string[] = [];
		const remaining = { ...failures };
		const fail = (step: Step) => {
			if ((remaining[step] ?? 0) > 0) {
				remaining[step]!--;
				throw unknownOutcome();
			}
		};
		const accepted = new Set<string>();
		const steps: ICloudProjectCreateSteps = {
			create: async request => { calls.push(`create:${request.commandId}`); bodies.push(JSON.stringify(request)); fail('create'); return { projectId: 'p1', coordinatorSessionId: options.coordinator === false ? undefined : 's1' }; },
			getCoordinatorSessionId: async () => undefined,
			ensureAutonomy: async (_project, _autonomy, commandId) => { calls.push(`autonomy:${commandId}`); fail('autonomy'); },
			sendFirstMessage: async (_session, commandId) => {
				calls.push(`send:${commandId}`);
				if (options.acceptedBeforeLoss && (remaining.send ?? 0) > 0) {
					accepted.add(commandId);
				}
				fail('send');
			},
			wasCommandAccepted: async commandId => accepted.has(commandId),
		};
		let saved: ICloudProjectCreatePlan | undefined;
		const storage = { load: () => saved, save: (plan: ICloudProjectCreatePlan | undefined) => { saved = plan; } };
		const plan = createCloudProjectCreatePlan({ name: 'n', repositoryIds: [], firstMessage: 'hello', autonomy: 'L2' });
		return { calls, bodies, steps, storage, plan, saved: () => saved };
	}

	test('resumes after each step fails with that step\'s own saved identifier and never creates twice', async () => {
		const { calls, steps, storage, plan, saved } = setup({ create: 1, send: 1, autonomy: 1 });
		const outcomes: string[] = [];
		for (let attempt = 0; attempt < 4; attempt++) {
			const outcome = await runCloudProjectCreate(saved() ?? plan, steps, storage);
			outcomes.push(outcome.kind === 'failed' ? `failed:${outcome.step}` : outcome.kind);
		}
		assert.deepStrictEqual({ outcomes, calls, remaining: saved() }, {
			outcomes: ['failed:create', 'failed:autonomy', 'failed:send', 'done'],
			calls: [
				`create:${plan.createCommandId}`, `create:${plan.createCommandId}`,
				`autonomy:${plan.autonomyCommandId}`, `autonomy:${plan.autonomyCommandId}`,
				`send:${plan.sendCommandId}`, `send:${plan.sendCommandId}`,
			],
			remaining: undefined,
		});
	});

	test('resends the creation body byte for byte, flat, with the mode, and with the chosen level', async () => {
		const { bodies, steps, storage, plan, saved } = setup({ create: 1 });
		await runCloudProjectCreate(plan, steps, storage);
		await runCloudProjectCreate(JSON.parse(JSON.stringify(saved())), steps, storage);
		assert.deepStrictEqual(bodies, Array(2).fill(`{"commandId":"${plan.createCommandId}","name":"n","mode":"selected","repositoryIds":[],"autonomy":"L2"}`));
	});

	test('sets the autonomy before the message, with no repositories, even while the coordinator is missing', async () => {
		const { calls, steps, storage, plan } = setup({}, { coordinator: false });
		const outcome = await runCloudProjectCreate(plan, steps, storage);
		assert.deepStrictEqual({ kind: outcome.kind, calls: calls.map(call => call.split(':')[0]) }, { kind: 'waitingForCoordinator', calls: ['create', 'autonomy'] });
	});

	test('keeps every autonomy choice, not only the lowest', () => {
		assert.deepStrictEqual(['L1', 'L3', 'L5'].map(autonomy => createCloudProjectCreatePlan({ name: 'n', repositoryIds: [], autonomy }).createRequest.autonomy), ['L1', 'L3', 'L5']);
	});

	test('looks up a message whose answer was lost instead of sending it again', async () => {
		const { calls, steps, storage, plan, saved } = setup({ send: 1 }, { acceptedBeforeLoss: true });
		await runCloudProjectCreate(plan, steps, storage);
		const outcome = await runCloudProjectCreate(saved()!, steps, storage);
		assert.deepStrictEqual({ kind: outcome.kind, sends: calls.filter(call => call.startsWith('send')).length }, { kind: 'done', sends: 1 });
	});

	test('keeps the plan when the project exists and the message is refused', async () => {
		const { steps, storage, plan, saved } = setup();
		steps.sendFirstMessage = async () => { throw new CloudProjectsApiError('no', 'forbidden', 403, false); };
		const outcome = await runCloudProjectCreate(plan, steps, storage);
		assert.deepStrictEqual({ kind: outcome.kind, projectId: saved()?.projectId }, { kind: 'failed', projectId: 'p1' });
	});

	test('a stored refusal of the first message is retried with a new identifier, a lost answer with the same one', async () => {
		const { calls, steps, storage, plan, saved } = setup();
		let refuse = true;
		steps.sendFirstMessage = async (_session, commandId) => {
			calls.push(`send:${commandId}`);
			if (refuse) {
				refuse = false;
				throw new CloudProjectsApiError('refused', 'rejected', 200, false);
			}
		};
		const first = await runCloudProjectCreate(plan, steps, storage);
		const newId = saved()!.sendCommandId;
		const second = await runCloudProjectCreate(saved()!, steps, storage);
		assert.deepStrictEqual({ first: first.kind, second: second.kind, changed: newId !== plan.sendCommandId, sends: calls.filter(call => call.startsWith('send')) }, {
			first: 'failed', second: 'done', changed: true, sends: [`send:${plan.sendCommandId}`, `send:${newId}`],
		});
	});

	test('a message whose lookup shows a stored refusal is sent again under a new identifier', async () => {
		const { calls, steps, storage, plan, saved } = setup({ send: 1 });
		steps.wasCommandAccepted = async () => 'rejected';
		await runCloudProjectCreate(plan, steps, storage);
		const newId = (await (async () => { await runCloudProjectCreate(saved()!, steps, storage); return calls.filter(call => call.startsWith('send')).map(call => call.slice(5)); })());
		assert.deepStrictEqual({ ids: newId.length, differs: newId[1] !== plan.sendCommandId }, { ids: 2, differs: true });
	});

	test('runs on the sample data to the end', async () => {
		const management = new CloudProjectsMockManagement();
		let saved: ICloudProjectCreatePlan | undefined;
		const outcome = await runCloudProjectCreate(createCloudProjectCreatePlan({ name: 'New', repositoryIds: ['1001'], firstMessage: 'hi', autonomy: 'L3' }), {
			create: async request => { const project = await management.createProject(request); return { projectId: project!.projectId, coordinatorSessionId: project?.coordinator?.sessionId }; },
			getCoordinatorSessionId: async id => (await management.getProject(id))?.coordinator?.sessionId,
			ensureAutonomy: (id, autonomy, commandId) => management.ensureProjectAutonomy(id, autonomy, commandId),
			sendFirstMessage: (session, commandId, text) => management.sendFirstMessage(session, commandId, text),
			wasCommandAccepted: id => management.wasCommandAccepted(id),
		}, { load: () => saved, save: plan => { saved = plan; } });
		assert.deepStrictEqual({ kind: outcome.kind, autonomy: [...management.projectAutonomy.values()], leftover: saved }, { kind: 'done', autonomy: ['L3'], leftover: undefined });
	});

	test('checks names', () => {
		assert.deepStrictEqual(['ok', ' x', 'x ', 'a\u0007b', 'é'.repeat(101), 'é'.repeat(100)].map(name => validateCloudProjectName(name, 100) === undefined), [true, false, false, false, false, true]);
	});
});

suite('Cloud Projects shared projects', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('writable false disables everything but deleting one\'s own project', () => {
		assert.deepStrictEqual({
			readOnly: getCloudProjectActionAvailability(false, false),
			shared: getCloudProjectActionAvailability(true, true).delete,
		}, {
			readOnly: { create: false, rename: false, appearance: false, repositories: false, stop: false, settings: false, delete: true },
			shared: false,
		});
	});

	test('reads events from the cursor, follows more, merges by identifier and starts over only when the cursor is unusable', async () => {
		const queries: CloudProjectsSharedEventsQuery[] = [];
		let mode: 'normal' | 'gone' | 'conflict' = 'normal';
		const client: ICloudProjectsSharedClient = {
			getProject: async () => undefined,
			getChat: async () => ({ canMessage: true, status: 'active' }),
			getEvents: async (_project, query) => {
				queries.push(query);
				if (hasKey(query, { after: true })) {
					if (mode === 'gone') {
						mode = 'normal';
						throw new CloudProjectsApiError('gone', 'cursor_expired', 410, false);
					}
					if (mode === 'conflict') {
						throw new CloudProjectsApiError('starting', 'chat_starting', 409, false);
					}
					return parseCloudProjectsSharedEvents({ events: [{ id: 'c', kind: 'assistant_message', text: 'three' }], cursor: 'c3', more: false });
				}
				return parseCloudProjectsSharedEvents({
					events: [{ id: 'a', kind: 'user_message', sender: { login: 'ann' }, text: 'one' }, null, { id: 'x', kind: 'turn_started' }, { id: 'b', kind: 'assistant_message', text: 'two' }],
					cursor: 'c1', more: true, earlier: true, earliest: 'e0',
				});
			},
			sendMessage: async () => { },
			abort: async () => { },
		};
		const backend = new CloudProjectsSharedChatBackend(client);
		const first = await backend.getSnapshot('p');
		mode = 'conflict';
		const refused = await backend.getSnapshot('p').catch(() => 'refused');
		mode = 'gone';
		await backend.getSnapshot('p');
		assert.deepStrictEqual({
			queries,
			firstMessages: first?.session.messages.map(message => `${message.id}:${message.text}`),
			status: first?.session.status,
			older: first?.history.before,
			refused,
		}, {
			queries: [{ latest: true }, { after: 'c1' }, { after: 'c3' }, { after: 'c3' }, { latest: true }, { after: 'c1' }],
			firstMessages: ['a:ann: one', 'b:two', 'c:three'],
			status: 'working',
			older: 'e0',
			refused: 'refused',
		});
	});

	test('an uncertain send is kept under its identifier and retried identically, not sent as a new message', async () => {
		const client = new CloudProjectsMockSharedClient();
		const sent: string[] = [];
		const original = client.sendMessage.bind(client);
		client.sendMessage = async (project, commandId, content) => { sent.push(`${commandId}:${content}`); return original(project, commandId, content); };
		client.uncertainNextSend = true;
		const backend = new CloudProjectsSharedChatBackend(client);
		let stored: readonly ICloudProjectsOutboxEntry[] = [];
		const outbox = new CloudProjectsOutbox(backend, { load: () => stored, save: entries => { stored = entries; } });
		const entry = await outbox.submit('p', CloudProjectsCommandKind.Send, { text: 'hi' });
		await outbox.reconcile('p');
		const afterReconcile = outbox.getEntries('p')[0].status;
		await outbox.retry(entry.commandId);
		const messages = (await backend.getSnapshot('p'))?.session.messages.filter(message => message.role === 'user').length;
		assert.deepStrictEqual({ status: entry.status, afterReconcile, sent: sent.map(value => value.split(':')[1]).length, sameId: new Set(sent).size, userMessages: messages }, {
			status: 'unknownOutcome', afterReconcile: 'unknownOutcome', sent: 2, sameId: 1, userMessages: 1,
		});
		outbox.dispose();
	});

	test('refuses empty and over-long messages without sending', async () => {
		const client = new CloudProjectsMockSharedClient();
		const backend = new CloudProjectsSharedChatBackend(client);
		const failures: string[] = [];
		for (const text of ['  ', 'é'.repeat(1001)]) {
			await backend.sendCommand('p', { commandId: 'c', kind: CloudProjectsCommandKind.Send, payload: { text } }).catch(error => failures.push((error as CloudProjectsApiError).code));
		}
		assert.deepStrictEqual(failures, ['invalid_message', 'invalid_message']);
	});
});

suite('Cloud Projects shared chat display', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('people\'s messages keep their sender prefix and are not hidden by the coordinator rules', () => {
		const { messages } = parseCloudProjectsSharedEvents({
			events: [
				{ id: 'a', kind: 'user_message', sender: { login: 'ann' }, text: '<local_work_ready>x' },
				{ id: 'b', kind: 'user_message', text: 'Project coordinator v2. hello' },
			]
		});
		assert.deepStrictEqual(presentCloudProjectsMessages(messages, { isStartOfHistory: true }).map(m => m.text), ['ann: <local_work_ready>x', 'Project coordinator v2. hello']);
	});

	test('only cursor errors start the transcript over: a 400 with another code does not', async () => {
		let failure: CloudProjectsApiError | undefined;
		const queries: CloudProjectsSharedEventsQuery[] = [];
		const client: ICloudProjectsSharedClient = {
			getProject: async () => undefined,
			getChat: async () => ({ canMessage: true, status: 'active' }),
			getEvents: async (_p, query) => {
				queries.push(query);
				if (failure && hasKey(query, { after: true })) {
					throw failure;
				}
				return parseCloudProjectsSharedEvents({ events: [{ id: 'a', kind: 'assistant_message', text: 'one' }], cursor: 'c1' });
			},
			sendMessage: async () => { },
			abort: async () => { },
		};
		const backend = new CloudProjectsSharedChatBackend(client);
		await backend.getSnapshot('p');
		failure = new CloudProjectsApiError('bad', 'thread_full', 400, false);
		const refused = await backend.getSnapshot('p').then(() => 'ok', () => 'refused');
		failure = new CloudProjectsApiError('bad', '', 400, false);
		const reset = await backend.getSnapshot('p').then(() => 'ok', () => 'refused');
		assert.deepStrictEqual({ refused, reset, queries }, { refused: 'refused', reset: 'ok', queries: [{ latest: true }, { after: 'c1' }, { after: 'c1' }, { latest: true }] });
	});

	test('a conversation that can\'t take messages says why', async () => {
		const states = [];
		for (const chat of [{ canMessage: true, status: 'ended' }, { canMessage: true, closed: 'repositories_changed' }, { canMessage: false, status: 'active' }]) {
			const backend = new CloudProjectsSharedChatBackend({ getProject: async () => undefined, getChat: async () => chat, getEvents: async () => parseCloudProjectsSharedEvents({ events: [] }), sendMessage: async () => { }, abort: async () => { } });
			states.push(deriveCloudProjectsChatState({ coordinatorSessionId: 'p', snapshot: await backend.getSnapshot('p') }).kind === 'closed' ? 'closed' : 'other');
		}
		assert.deepStrictEqual(states, ['closed', 'closed', 'closed']);
	});
});
