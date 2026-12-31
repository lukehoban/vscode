/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProjectMessage } from '../../common/cloudProjects.js';
import { CLOUD_PROJECTS_HIDDEN_WORKING_POLL_MS, CloudProjectsMessageRestorer, CloudProjectsSharedRead, getCloudProjectsPollDelay, ICloudProjectsPollInput } from '../../common/cloudProjectsChatPolling.js';

const visibleIdle: ICloudProjectsPollInput = { isWorking: false, windowHidden: false, windowFocused: true, tabVisible: true, activeIntervalMs: 3000, idleIntervalMs: 4000, maxIntervalMs: 120_000, failures: 0 };

function message(id: string, digest: string): ICloudProjectMessage {
	return { id, role: 'assistant', text: 'short', content: { cursor: `c-${id}`, bytes: 10, digest } } as unknown as ICloudProjectMessage;
}

suite('Cloud Projects chat polling', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('an idle chat in a hidden tab does not poll, a working one polls slowly, a visible one as before', () => {
		const delays = [
			getCloudProjectsPollDelay(visibleIdle),
			getCloudProjectsPollDelay({ ...visibleIdle, tabVisible: false }),
			getCloudProjectsPollDelay({ ...visibleIdle, tabVisible: false, isWorking: true }),
			getCloudProjectsPollDelay({ ...visibleIdle, isWorking: true }),
			getCloudProjectsPollDelay({ ...visibleIdle, isWorking: true, windowHidden: true }),
			getCloudProjectsPollDelay({ ...visibleIdle, windowFocused: false }),
		];
		assert.deepStrictEqual(delays, [4000, undefined, CLOUD_PROJECTS_HIDDEN_WORKING_POLL_MS, 3000, undefined, undefined]);
	});

	test('failures back the delay off and a retry-after is honoured', () => {
		assert.deepStrictEqual([
			getCloudProjectsPollDelay({ ...visibleIdle, failures: 2 }),
			getCloudProjectsPollDelay({ ...visibleIdle, retryAfterMs: 30_000 }),
		], [16_000, 30_000]);
	});

	test('an unchanged restored message is not read again, a changed one is, and a failure is retried later', async () => {
		let time = 0;
		const reads: string[] = [];
		let fail = true;
		const restorer = new CloudProjectsMessageRestorer(async m => {
			reads.push(`${m.id}:${m.content?.digest}`);
			if (fail) {
				throw new Error('offline');
			}
			return { ...m, text: 'whole', content: undefined };
		}, () => time);

		const first = message('m1', 'd1');
		const results = [await restorer.restore(first)];
		results.push(await restorer.restore(first));
		time = 61_000;
		fail = false;
		results.push(await restorer.restore(first));
		results.push(await restorer.restore(first));
		results.push(await restorer.restore(message('m1', 'd2')));
		assert.deepStrictEqual({ results: results.map(r => r?.text), reads }, {
			results: [undefined, undefined, 'whole', 'whole', 'whole'],
			reads: ['m1:d1', 'm1:d1', 'm1:d2'],
		});
	});

	test('the Inbox read is shared between callers and kept for a while', async () => {
		let time = 0;
		let reads = 0;
		const shared = new CloudProjectsSharedRead(async () => ++reads, 15_000, () => time);
		const together = await Promise.all([shared.read(), shared.read(), shared.read()]);
		time = 5000;
		const cached = await shared.read();
		time = 20_000;
		const later = await shared.read();
		assert.deepStrictEqual({ together, cached, later, reads }, { together: [1, 1, 1], cached: 1, later: 2, reads: 2 });
	});

	test('a failed shared read is not kept', async () => {
		let attempts = 0;
		const shared = new CloudProjectsSharedRead(async () => {
			if (++attempts === 1) {
				throw new Error('offline');
			}
			return attempts;
		}, 15_000, () => 0);
		const first = await shared.read().then(() => 'ok', () => 'failed');
		assert.deepStrictEqual([first, await shared.read()], ['failed', 2]);
	});

	test('a restored message is not read again when only its cursor changes, and a failure is logged', async () => {
		let reads = 0;
		const errors: unknown[] = [];
		const restorer = new CloudProjectsMessageRestorer(async m => { reads++; return m; }, () => 0, e => errors.push(e));
		const base = message('m1', 'd1');
		await restorer.restore(base);
		await restorer.restore({ ...base, content: { ...base.content!, cursor: 'other' } });
		const failing = new CloudProjectsMessageRestorer(async () => { throw new Error('x'); }, () => 0, e => errors.push(e));
		await failing.restore(base);
		await failing.restore(base);
		assert.deepStrictEqual({ reads, errors: errors.length }, { reads: 1, errors: 1 });
	});
});
