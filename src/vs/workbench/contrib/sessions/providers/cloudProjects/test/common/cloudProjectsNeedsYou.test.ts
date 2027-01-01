/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsNeedsYou } from '../../common/cloudProjectsNeedsYou.js';

suite('Cloud Projects needs-you entry', () => {

	const store = ensureNoDisposablesAreLeakedInTestSuite();

	async function settle(): Promise<void> {
		await new Promise<void>(resolve => setTimeout(resolve, 0));
	}

	test('shows a count with an Open Inbox action, nothing at zero, and nothing after a failed read', async () => {
		let time = 0;
		const reads: Array<number | Error> = [2, 0, 1, new Error('offline')];
		let opened = 0;
		const needsYou = store.add(new CloudProjectsNeedsYou(async () => {
			const next = reads.shift()!;
			if (next instanceof Error) {
				throw next;
			}
			return next;
		}, () => opened++, () => time));

		const seen: Array<string | undefined> = [];
		const record = async () => {
			needsYou.refresh();
			await settle();
			const status = needsYou.describe();
			seen.push(status ? `${status.message}|${status.kind === 'live' ? status.action?.label : ''}` : undefined);
		};
		await record();
		await needsYou.describe()?.action?.run();
		time += 10_000;
		await record(); // throttled: still the first count
		time += 30_000;
		await record(); // zero
		time += 30_000;
		await record(); // one
		time += 30_000;
		await record(); // failed read hides the stale count

		assert.deepStrictEqual({ seen, opened }, {
			seen: [
				'Needs you: 2 items are waiting in this project\'s Inbox.|Open Inbox',
				'Needs you: 2 items are waiting in this project\'s Inbox.|Open Inbox',
				undefined,
				'Needs you: 1 item is waiting in this project\'s Inbox.|Open Inbox',
				undefined,
			],
			opened: 1,
		});
	});
});
