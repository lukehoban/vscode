/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { ICloudProjectsDataProvider } from '../../common/cloudProjectsDataClient.js';
import { CloudProjectsInboxModel, getCloudProjectsInboxActionUrl } from '../../common/cloudProjectsInboxModel.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { CloudProjectsPendingWrites } from '../../common/cloudProjectsViewModelBase.js';
import { CloudProjectsWorkersModel } from '../../common/cloudProjectsWorkersModel.js';

/** Fails the first `failures` calls of the named method with the given error, recording each command identifier. */
function failing(provider: CloudProjectsMockDataClient, method: 'respondToInboxEntry' | 'startWorker', error: Error, failures: number, ids: (string | undefined)[]): ICloudProjectsDataProvider {
	let remaining = failures;
	return new Proxy(provider, {
		get(target, property, receiver) {
			if (property !== method) {
				const value = Reflect.get(target, property, receiver);
				return typeof value === 'function' ? value.bind(target) : value;
			}
			return async (...args: unknown[]) => {
				const options = args[method === 'startWorker' ? 3 : 2] as { commandId?: string } | undefined;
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
		const outcome = await model.respond('inbox-question', 'editor');
		assert.deepStrictEqual({ outcome, items: model.items.map(item => item.itemId), badge: model.openCount }, {
			outcome: { kind: 'done' }, items: ['inbox-review'], badge: 1,
		});
	});

	test('an unknown outcome resends the same command id, a refusal uses a new one', async () => {
		const ids: (string | undefined)[] = [];
		const unknown = failing(new CloudProjectsMockDataClient(), 'respondToInboxEntry', new CloudProjectsApiError('x', 'unknown_outcome', undefined, true), 1, ids);
		const model = store.add(new CloudProjectsInboxModel(unknown, 'project-aster'));
		const first = await model.respond('inbox-question', 'editor');
		const second = await model.respond('inbox-question', 'editor');

		const refusedIds: (string | undefined)[] = [];
		const refused = store.add(new CloudProjectsInboxModel(failing(new CloudProjectsMockDataClient(), 'respondToInboxEntry', new CloudProjectsApiError('No.', 'inbox_delivery_failed', 503, false), 1, refusedIds), 'project-aster'));
		const refusal = await refused.respond('inbox-question', 'editor');
		await refused.respond('inbox-question', 'editor');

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
		const model = store.add(new CloudProjectsWorkersModel(new CloudProjectsMockDataClient(), 'session-coordinator'));
		await model.refresh();
		const active = model.workers.map(worker => worker.sessionId);
		await model.setView('archived');
		assert.deepStrictEqual({ active, archived: model.workers.map(worker => worker.sessionId) }, { active: ['session-review', 'session-tests'], archived: ['session-old'] });
	});

	test('archiving a running worker cancels it first and removes it from the active list', async () => {
		const model = store.add(new CloudProjectsWorkersModel(new CloudProjectsMockDataClient(), 'session-coordinator'));
		await model.refresh();
		const running = model.workers.find(worker => worker.sessionId === 'session-review')!;
		const outcome = await model.archive(running);
		assert.deepStrictEqual({ outcome, wasRunning: model.isRunning(running), active: model.workers.map(worker => worker.sessionId) }, { outcome: { kind: 'done' }, wasRunning: true, active: ['session-tests'] });
	});

	test('starting a worker adds it and retains the id when the outcome is unknown', async () => {
		const ids: (string | undefined)[] = [];
		const provider = failing(new CloudProjectsMockDataClient(), 'startWorker', new TypeError('network'), 1, ids);
		const model = store.add(new CloudProjectsWorkersModel(provider, 'session-coordinator'));
		const first = await model.startWorker('Fix the build');
		const second = await model.startWorker('Fix the build');
		assert.deepStrictEqual({ first, second, sameId: ids[0] === ids[1], count: model.workers.length }, { first: { kind: 'unknown' }, second: { kind: 'done' }, sameId: true, count: 3 });
	});

	test('opening a worker targets its chat without sending anything', () => {
		const model = store.add(new CloudProjectsWorkersModel(new CloudProjectsMockDataClient(), 'session-coordinator'));
		assert.strictEqual(model.getChatResource({ sessionId: 'session-review' }).path.endsWith('session-review'), true);
	});
});
