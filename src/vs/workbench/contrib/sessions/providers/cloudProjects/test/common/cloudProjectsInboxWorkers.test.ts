/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { ICloudProjectsDataProvider } from '../../common/cloudProjectsDataClient.js';
import { buildCloudProjectInboxAnswers, validateCloudProjectInboxAnswers, normalizeCloudProjectInboxReply, createCloudProjectInboxSelectedAnswer, getCloudProjectInboxDefaultInputs, getCloudProjectInboxDraftClearing, getCloudProjectInboxPermission, ICloudProjectInboxQuestion, parseCloudProjectInboxEntry } from '../../common/cloudProjectsDataModels.js';
import { CloudProjectsInboxModel, getCloudProjectsInboxActionUrl } from '../../common/cloudProjectsInboxModel.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { CloudProjectsPendingWrites } from '../../common/cloudProjectsViewModelBase.js';
import { describeCloudProjectsArchiveFinishedResult } from '../../common/cloudProjectsWorkersPresentation.js';
import { CloudProjectsWorkersModel } from '../../common/cloudProjectsWorkersModel.js';

/** Fails the first `failures` calls of the named method with the given error, recording each command identifier. */
function failing(provider: CloudProjectsMockDataClient, method: 'respondToInboxEntry', error: Error, failures: number, ids: (string | undefined)[]): ICloudProjectsDataProvider {
	let remaining = failures;
	return new Proxy(provider, {
		get(target, property, receiver) {
			if (property !== method) {
				const value = Reflect.get(target, property, receiver);
				return typeof value === 'function' ? value.bind(target) : value;
			}
			return async (...args: unknown[]) => {
				const options = args[3] as { commandId?: string } | undefined;
				ids.push(options?.commandId);
				if (remaining-- > 0) {
					throw error;
				}
				return (target[method] as (...a: unknown[]) => Promise<unknown>)(...args);
			};
		},
	});
}

suite('Cloud Projects inbox and workers', () => {

	const store = ensureNoDisposablesAreLeakedInTestSuite();

	test('inbox tabs load their own items and the badge counts open items', async () => {
		const model = store.add(new CloudProjectsInboxModel(new CloudProjectsMockDataClient(), 'project-aster'));
		await model.refresh();
		const open = model.items.map(item => item.itemId);
		await model.setTab('resolved');
		assert.deepStrictEqual({ open, resolved: model.items.map(item => item.itemId), badge: model.openCount }, {
			open: ['inbox-question', 'inbox-review'], resolved: ['inbox-done'], badge: 2,
		});
	});

	test('answering settles the item and refreshes the badge', async () => {
		const model = store.add(new CloudProjectsInboxModel(new CloudProjectsMockDataClient(), 'project-aster'));
		await model.refresh();
		const outcome = await model.respond(model.items[0], 'accept', { answers: createCloudProjectInboxSelectedAnswer('scheme', 'editor') });
		assert.deepStrictEqual({ outcome, items: model.items.map(item => item.itemId), badge: model.openCount }, {
			outcome: { kind: 'done' }, items: ['inbox-review'], badge: 1,
		});
	});

	test('an unknown outcome resends the same command id, a refusal uses a new one', async () => {
		const ids: (string | undefined)[] = [];
		const unknown = failing(new CloudProjectsMockDataClient(), 'respondToInboxEntry', new CloudProjectsApiError('x', 'unknown_outcome', undefined, true), 1, ids);
		const model = store.add(new CloudProjectsInboxModel(unknown, 'project-aster'));
		await model.refresh();
		const first = await model.respond(model.items[0], 'accept');
		const second = await model.respond(model.items[0], 'accept');

		const refusedIds: (string | undefined)[] = [];
		const refused = store.add(new CloudProjectsInboxModel(failing(new CloudProjectsMockDataClient(), 'respondToInboxEntry', new CloudProjectsApiError('No.', 'inbox_delivery_failed', 503, false), 1, refusedIds), 'project-aster'));
		await refused.refresh();
		const refusal = await refused.respond(refused.items[0], 'accept');
		await refused.respond(refused.items[0], 'accept');

		assert.deepStrictEqual({ first, second, sameId: ids[0] === ids[1], refusal, newId: refusedIds[0] !== refusedIds[1] }, {
			first: { kind: 'unknown' }, second: { kind: 'done' }, sameId: true, refusal: { kind: 'refused', message: 'No.' }, newId: true,
		});
	});

	test('a changed payload never reuses the identifier of an unknown outcome', async () => {
		let counter = 0;
		const writes = new CloudProjectsPendingWrites(() => `id-${++counter}`);
		const unknown = new CloudProjectsApiError('x', 'unknown_outcome', undefined, true);
		const used: string[] = [];
		await writes.run('a:1', async id => { used.push(id); throw unknown; });
		await writes.run('a:1', async id => { used.push(id); });
		await writes.run('a:2', async id => { used.push(id); });
		assert.deepStrictEqual(used, ['id-1', 'id-1', 'id-2']);
	});

	test('only GitHub URLs can be opened from approve and merge actions', () => {
		assert.deepStrictEqual([
			getCloudProjectsInboxActionUrl({ url: 'https://github.com/octo/r/pull/1' }),
			getCloudProjectsInboxActionUrl({ url: 'https://evil.example/x' }),
			getCloudProjectsInboxActionUrl({ url: 'javascript:alert(1)' }),
		], ['https://github.com/octo/r/pull/1', undefined, undefined]);
	});

	test('workers list the coordinator children and toggle archived', async () => {
		const model = store.add(new CloudProjectsWorkersModel(new CloudProjectsMockDataClient(), 'session-coordinator', 'project-aster'));
		await model.refresh();
		const active = model.workers.map(worker => worker.sessionId);
		await model.setView('archived');
		assert.deepStrictEqual({ active, archived: model.workers.map(worker => worker.sessionId) }, { active: ['session-review', 'session-tests'], archived: ['session-old'] });
	});

	test('a partial worker list is reported, shows only the coordinator children, and nothing is archived from it', async () => {
		const archived: string[] = [];
		const provider = new Proxy(new CloudProjectsMockDataClient(), {
			get(target, property, receiver) {
				if (property === 'listProjectWorkers') {
					return async () => ({ complete: false, workers: [{ sessionId: 'w', status: 'idle', parentSessionId: 'c' }, { sessionId: 'nested', status: 'idle', parentSessionId: 'w' }] });
				}
				if (property === 'archiveSession') {
					return async (session: { sessionId: string }) => { archived.push(session.sessionId); };
				}
				const value = Reflect.get(target, property, receiver);
				return typeof value === 'function' ? value.bind(target) : value;
			}
		}) as ICloudProjectsDataProvider;
		const model = store.add(new CloudProjectsWorkersModel(provider, 'c', 'p'));
		await model.refresh();
		const result = await model.archiveFinished(['w']);
		assert.deepStrictEqual({ shown: model.workers.map(worker => worker.sessionId), complete: model.complete, readFailed: result.readFailed, archived }, { shown: ['w'], complete: false, readFailed: true, archived: [] });
	});

	test('archiving a running worker cancels it first and removes it from the active list', async () => {
		const model = store.add(new CloudProjectsWorkersModel(new CloudProjectsMockDataClient(), 'session-coordinator', 'project-aster'));
		await model.refresh();
		const running = model.workers.find(worker => worker.sessionId === 'session-review')!;
		const outcome = await model.archive(running);
		assert.deepStrictEqual({ outcome, wasRunning: model.isRunning(running), active: model.workers.map(worker => worker.sessionId) }, { outcome: { kind: 'done' }, wasRunning: true, active: ['session-tests'] });
	});

	suite('Archive All Finished', () => {
		type Session = { sessionId: string; status: string; activeTurnId?: string; parentSessionId?: string };
		const session = (sessionId: string, status: string, extra: Partial<Session> = {}): Session => ({ sessionId, status, ...extra });

		/** `reads` are the successive results of listing the sessions; the last repeats. A read may be an Error. */
		function create(reads: (Session[] | Error)[]) {
			const archived: string[] = [];
			const cancelled: string[] = [];
			let read = 0;
			const provider = new Proxy(new CloudProjectsMockDataClient(), {
				get(target, property, receiver) {
					const value = Reflect.get(target, property, receiver);
					if (property === 'listProjectWorkers') {
						return async () => {
							const next = reads[Math.min(read++, reads.length - 1)];
							if (next instanceof Error) {
								throw next;
							}
							return { workers: next, complete: true };
						};
					}
					if (property === 'archiveSession') {
						return async (worker: Session) => {
							if (worker.sessionId === 'bad') {
								throw new Error('nope');
							}
							archived.push(worker.sessionId);
						};
					}
					if (property === 'cancelSession') {
						return async (sessionId: string) => { cancelled.push(sessionId); };
					}
					return typeof value === 'function' ? value.bind(target) : value;
				}
			});
			return { model: store.add(new CloudProjectsWorkersModel(provider, 'session-coordinator', 'project')), archived, cancelled };
		}

		test('only workers still finished are archived, nothing is cancelled and failures are reported', async () => {
			const { model, archived, cancelled } = create([[session('done', 'completed'), session('bad', 'failed'), session('busy', 'running'), session('turn', 'idle', { activeTurnId: 't1' }), session('wait', 'needs_answer'), session('odd', 'mystery')]]);
			const result = await model.archiveFinished(['done', 'bad', 'busy', 'turn', 'wait', 'odd', 'gone']);
			assert.deepStrictEqual({ archived, cancelled, result: { read: result.readFailed, archived: result.archived, skipped: result.skipped, failed: result.failed.map(f => f.sessionId) } }, { archived: ['done'], cancelled: [], result: { read: false, archived: 1, skipped: ['busy', 'turn', 'wait', 'odd', 'gone'], failed: ['bad'] } });
		});

		test('a worker that became running after confirmation is not archived', async () => {
			const { model, archived, cancelled } = create([[session('a', 'running'), session('b', 'completed')]]);
			const result = await model.archiveFinished(['a', 'b']);
			assert.deepStrictEqual({ archived, cancelled, skipped: result.skipped }, { archived: ['b'], cancelled: [], skipped: ['a'] });
		});

		test('a worker that started during a long loop is skipped by the periodic re-read', async () => {
			const ids = ['w1', 'w2', 'w3', 'w4', 'w5', 'w6'];
			const { model, archived } = create([ids.map(id => session(id, 'completed')), ids.map(id => session(id, id === 'w6' ? 'running' : 'completed'))]);
			const result = await model.archiveFinished(ids);
			assert.deepStrictEqual({ archived, skipped: result.skipped }, { archived: ['w1', 'w2', 'w3', 'w4', 'w5'], skipped: ['w6'] });
		});

		test('nothing is archived when the workers cannot be read again', async () => {
			const { model, archived } = create([new Error('offline')]);
			const result = await model.archiveFinished(['a']);
			assert.deepStrictEqual({ archived, readFailed: result.readFailed, message: describeCloudProjectsArchiveFinishedResult(result).includes('nothing was archived') }, { archived: [], readFailed: true, message: true });
		});

		test('a finished parent with an unfinished descendant is skipped', async () => {
			const { model, archived } = create([[session('parent', 'completed'), session('child', 'completed', { parentSessionId: 'parent' }), session('grandchild', 'running', { parentSessionId: 'child' }), session('solo', 'completed')]]);
			const result = await model.archiveFinished(['parent', 'solo']);
			assert.deepStrictEqual({ archived, skipped: result.skipped }, { archived: ['solo'], skipped: ['parent'] });
		});

		test('a child archived with its parent is neither skipped nor counted again', async () => {
			const { model, archived } = create([[session('parent', 'completed'), session('child', 'completed', { parentSessionId: 'parent' })], [session('other', 'completed')]]);
			const result = await model.archiveFinished(['parent', 'child']);
			assert.deepStrictEqual({ archived, count: result.archived, skipped: result.skipped }, { archived: ['parent'], count: 1, skipped: [] });
		});

		test('the message separates archived, skipped and failed with singular forms', () => {
			assert.deepStrictEqual([
				describeCloudProjectsArchiveFinishedResult({ readFailed: false, archived: 1, skipped: ['a'], failed: [] }),
				describeCloudProjectsArchiveFinishedResult({ readFailed: false, archived: 2, skipped: [], failed: [{ sessionId: 'x', outcome: { kind: 'unknown' } }] }),
			], [
				'Archived 1 worker. Skipped 1 worker that is no longer finished or has a descendant that is not finished.',
				'Archived 2 workers. 1 worker could not be archived; try again.',
			]);
		});
	});

	test('opening a worker targets its chat without sending anything', () => {
		const model = store.add(new CloudProjectsWorkersModel(new CloudProjectsMockDataClient(), 'session-coordinator', 'project-aster'));
		assert.strictEqual(model.getChatResource({ sessionId: 'session-review' }).path.endsWith('session-review'), true);
	});

	test('several questions of mixed kinds are all answered; required ones must be present and optional ones are skipped', () => {
		const choices = [{ id: 'a', label: 'A' }, { id: 'b', label: 'B' }];
		const base = { title: undefined, text: 'q', multiple: false, choices: [], allowFreeformInput: false };
		const questions: ICloudProjectInboxQuestion[] = [
			{ ...base, id: 'one', kind: 'single-select', required: true, choices },
			{ ...base, id: 'many', kind: 'multi-select', required: true, choices, multiple: true },
			{ ...base, id: 'note', kind: 'text', required: false },
			{ ...base, id: 'count', kind: 'integer', required: true },
			{ ...base, id: 'flag', kind: 'boolean', required: true },
			{ ...base, id: 'odd', kind: 'unknown', required: false },
		];
		const complete = buildCloudProjectInboxAnswers(questions, { one: 'a', many: ['a', 'b', 'zzz'], count: 3, flag: false });
		const incomplete = buildCloudProjectInboxAnswers(questions, { one: 'nope', many: [], count: 1.5 });
		assert.deepStrictEqual({ complete, incomplete: incomplete.missing, none: buildCloudProjectInboxAnswers([], {}) }, {
			complete: {
				missing: [], invalid: [], answers: {
					one: { state: 'submitted', value: { kind: 'selected', value: 'a' } },
					many: { state: 'submitted', value: { kind: 'selected-many', value: ['a', 'b'] } },
					note: { state: 'skipped' },
					count: { state: 'submitted', value: { kind: 'number', value: 3 } },
					flag: { state: 'submitted', value: { kind: 'boolean', value: false } },
					odd: { state: 'skipped' },
				},
			},
			incomplete: ['one', 'many', 'count', 'flag'], none: { missing: [], invalid: [] },
		});
	});

	test('a successful write clears only the part of the draft it used', () => {
		assert.deepStrictEqual(
			(['answer', 'accept', 'decline', 'cancel', 'reply', 'snooze'] as const).map(kind => getCloudProjectInboxDraftClearing(kind)),
			[{ answers: true, reply: false }, { answers: true, reply: false }, { answers: true, reply: false }, { answers: true, reply: false }, { answers: false, reply: true }, { answers: false, reply: false }]);
	});

	test('freeform input and defaults are parsed leniently and used when answering', () => {
		const entry = parseCloudProjectInboxEntry({
			id: 'i', kind: 'question', state: 'open', elicitation: {
				kind: 'inputRequest', request: {
					id: 'r', questions: [
						{ id: 'pick', kind: 'single-select', allowFreeformInput: true, defaultValue: 'b', options: [{ id: 'a', label: 'A' }, { id: 'b', label: 'B' }] },
						{ id: 'n', kind: 'number', min: 1, max: 5, defaultValue: 3 },
						{ id: 'bad', kind: 'text', defaultValue: 7, allowFreeformInput: 'yes' },
					]
				}
			},
		})!;
		const questions = entry.questions;
		const defaults = getCloudProjectInboxDefaultInputs(questions);
		const withText = buildCloudProjectInboxAnswers(questions, defaults, { pick: ' other ' });
		const typedOnly = buildCloudProjectInboxAnswers(questions, { n: 2 }, { pick: 'mine' });
		assert.deepStrictEqual({ flags: questions.map(q => q.allowFreeformInput), defaults, picked: withText.answers?.pick, typedOnly: typedOnly.answers?.pick }, {
			flags: [true, false, false],
			defaults: { pick: 'b', n: 3 },
			picked: { state: 'submitted', value: { kind: 'selected', value: 'other', freeformValues: ['other'] } },
			typedOnly: { state: 'submitted', value: { kind: 'selected', value: 'mine', freeformValues: ['mine'] } },
		});
	});

	test('answers respect the response limits and replies reject forbidden characters', () => {
		const question = (id: string, kind: 'text' | 'multi-select') => ({ id, kind, text: '', required: false, choices: [{ id: 'a', label: 'A' }], multiple: kind === 'multi-select', allowFreeformInput: true });
		const long = 'x'.repeat(4001);
		assert.deepStrictEqual({
			longText: buildCloudProjectInboxAnswers([question('t', 'text')], { t: long }).invalid,
			multi: buildCloudProjectInboxAnswers([question('m', 'multi-select')], { m: ['a'] }, { m: 'more' }).answers?.m,
			tooMany: validateCloudProjectInboxAnswers(Object.fromEntries(['1', '2', '3', '4', '5', '6'].map(id => [id, { state: 'skipped' } as const]))) !== undefined,
			tooLarge: validateCloudProjectInboxAnswers({ a: { state: 'submitted', value: { kind: 'text', value: 'y'.repeat(4000) } }, b: { state: 'submitted', value: { kind: 'text', value: 'y'.repeat(4000) } }, c: { state: 'submitted', value: { kind: 'text', value: 'y'.repeat(4000) } }, d: { state: 'submitted', value: { kind: 'text', value: 'y'.repeat(4000) } } }) !== undefined,
			freeformOnText: validateCloudProjectInboxAnswers({ a: { state: 'submitted', value: { kind: 'text', value: 'y', freeformValues: ['z'] } } }) !== undefined,
			duplicates: validateCloudProjectInboxAnswers({ a: { state: 'submitted', value: { kind: 'selected-many', value: ['a', 'a'] } } }) !== undefined,
			replies: ['a\r\nb ', 'a\u202Eb', 'a\u2028b', 'a\u0000b', 'a\tb'].map(normalizeCloudProjectInboxReply),
		}, {
			longText: ['t'],
			multi: { state: 'submitted', value: { kind: 'selected-many', value: ['a'], freeformValues: ['more'] } },
			tooMany: true, tooLarge: true, freeformOnText: true, duplicates: true,
			replies: ['a\nb', undefined, undefined, undefined, 'a\tb'],
		});
	});

	test('text limits bound the length and defaults naming unknown options are dropped', () => {
		const entry = parseCloudProjectInboxEntry({
			id: 'i', kind: 'question', state: 'open', elicitation: {
				kind: 'inputRequest', request: {
					id: 'r', questions: [
						{ id: 't', kind: 'text', min: 3, max: 5 },
						{ id: 'one', kind: 'single-select', defaultValue: 'gone', options: [{ id: 'a', label: 'A' }] },
						{ id: 'many', kind: 'multi-select', defaultValue: ['a', 'gone'], options: [{ id: 'a', label: 'A' }] },
					]
				}
			},
		})!;
		const tooShort = buildCloudProjectInboxAnswers(entry.questions, { t: 'ab' });
		const tooLong = buildCloudProjectInboxAnswers(entry.questions, { t: 'abcdef' });
		const fine = buildCloudProjectInboxAnswers(entry.questions, { t: 'abcd' });
		const blank = buildCloudProjectInboxAnswers(entry.questions, { t: '  ' });
		const blankRequired = buildCloudProjectInboxAnswers([{ ...entry.questions[0], required: true }], { t: '' });
		assert.deepStrictEqual({ invalid: blank.invalid, skipped: blank.answers?.t, requiredMissing: blankRequired.missing, requiredInvalid: blankRequired.invalid }, { invalid: [], skipped: { state: 'skipped' }, requiredMissing: ['t'], requiredInvalid: [] });
		assert.deepStrictEqual({ defaults: getCloudProjectInboxDefaultInputs(entry.questions), tooShort: tooShort.invalid, tooLong: tooLong.invalid, fine: fine.invalid }, { defaults: { many: ['a'] }, tooShort: ['t'], tooLong: ['t'], fine: [] });
	});

	test('a number outside its range is reported and nothing is sent', async () => {
		const provider = new CloudProjectsMockDataClient();
		let sent = 0;
		const watched = new Proxy(provider, {
			get: (target, property, receiver) => {
				if (property === 'respondToInboxEntry') {
					return async () => { sent++; };
				}
				return Reflect.get(target, property, receiver).bind?.(target) ?? Reflect.get(target, property, receiver);
			},
		});
		const model = store.add(new CloudProjectsInboxModel(watched, 'project-aster'));
		await model.refresh();
		const item = { ...model.items[0], answerable: true, questions: [{ id: 'n', kind: 'number' as const, text: 'n', required: false, choices: [], multiple: false, allowFreeformInput: false, minimum: 1, maximum: 5 }] };
		const outcome = await model.answer(item, { n: 9 });
		assert.deepStrictEqual({ kind: outcome.kind, sent }, { kind: 'failed', sent: 0 });
	});

	test('answering with a required question missing sends nothing', async () => {
		const model = store.add(new CloudProjectsInboxModel(new CloudProjectsMockDataClient(), 'project-aster'));
		await model.refresh();
		const outcome = await model.answer(model.items[0], {});
		assert.strictEqual(outcome.kind, 'failed');
		assert.strictEqual((await model.answer(model.items[0], { scheme: 'editor' })).kind, 'done');
	});

	test('a permission can be allowed only when its whole request text is available', () => {
		const make = (message: string | undefined) => parseCloudProjectInboxEntry({ id: 'p', kind: 'question', state: 'open', origin: { kind: 'session', sessionId: 's', requestKind: 'permission' }, elicitation: { kind: 'inputRequest', request: { id: 'r', ...(message === undefined ? {} : { message }), questions: [] } } })!;
		assert.deepStrictEqual([make('Run npm test'), make(undefined), make('   '), make('x'.repeat(30_000))].map(item => getCloudProjectInboxPermission(item).canAllow), [true, false, false, false]);
		assert.strictEqual(getCloudProjectInboxPermission(parseCloudProjectInboxEntry({ id: 'q', kind: 'question', state: 'open' })!).isPermission, false);
	});

	test('a refusal that carries the current item replaces the stale one and maps to a specific outcome', async () => {
		const provider = new CloudProjectsMockDataClient();
		const refuse = (code: string, body: unknown) => new Proxy(provider, {
			get: (target, property, receiver) => property === 'respondToInboxEntry'
				? async () => { throw new CloudProjectsApiError('x', code, 409, false, undefined, body); }
				: Reflect.get(target, property, receiver).bind?.(target) ?? Reflect.get(target, property, receiver),
		});
		const model = store.add(new CloudProjectsInboxModel(refuse('inbox_request_stale', { error: { code: 'inbox_request_stale' }, item: { id: 'inbox-question', kind: 'question', state: 'open', title: 'Newer title', elicitation: { request: { id: 'request-2', questions: [] } } } }), 'project-aster'));
		await model.refresh();
		const stale = await model.respond(model.items[0], 'decline');
		const title = model.items[0].title;
		const resolved = await store.add(new CloudProjectsInboxModel(refuse('inbox_item_resolved', undefined), 'project-aster')).respond((await provider.listInboxEntries('project-aster', 'open')).items[0], 'decline');
		assert.deepStrictEqual({ stale, title, resolved }, { stale: { kind: 'stale' }, title: 'Newer title', resolved: { kind: 'alreadyResolved' } });
	});

	test('the open list is not reported empty when more pages remain', async () => {
		const provider = new CloudProjectsMockDataClient();
		const paged = new Proxy(provider, {
			get: (target, property, receiver) => property === 'listInboxEntries'
				? async () => ({ items: [], nextCursor: 'more' })
				: Reflect.get(target, property, receiver).bind?.(target) ?? Reflect.get(target, property, receiver),
		});
		const model = store.add(new CloudProjectsInboxModel(paged, 'project-aster'));
		await model.refresh();
		assert.deepStrictEqual({ items: model.items.length, hasMore: model.hasMore }, { items: 0, hasMore: true });
	});
});
