/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { timeout } from '../../../../../../../base/common/async.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { parseCloudProjectActivity } from '../../common/cloudProjectsActivity.js';
import { getCloudProjectMergedPullRequests, getCloudProjectOpenPullRequests, ICloudProjectOpenPullRequest } from '../../common/cloudProjectsNeedsAttention.js';
import { CloudProjectOverviewMock, CloudProjectPullRequestMockReader } from '../../common/cloudProjectsOverviewMock.js';
import { CloudProjectPullRequestRateLimitError, CloudProjectPullRequestStates, ICloudProjectPullRequestDetails } from '../../common/cloudProjectsPullRequestStates.js';

function pullRequest(number: number): ICloudProjectOpenPullRequest {
	return { url: `https://github.com/o/r/pull/${number}`, label: `Pull request #${number}`, repository: 'o/r', number };
}

suite('Cloud Projects pull request states', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	function create(read: (number: number) => Promise<ICloudProjectPullRequestDetails>, now?: () => number): CloudProjectPullRequestStates {
		return store.add(new CloudProjectPullRequestStates(() => ({ read: (_owner, _repository, number) => read(number) }), now));
	}

	function summarize(states: CloudProjectPullRequestStates, pullRequests: readonly ICloudProjectOpenPullRequest[]) {
		const { open, unreadable, checking, unchecked } = states.group(pullRequests);
		return { open: open.map(({ label }) => label), unreadable: unreadable.map(({ label }) => label), checking, unchecked };
	}

	test('only confirmed pull requests are open, with their real title, and unreadable ones stay apart', async () => {
		const states = create(async number => {
			switch (number) {
				case 1: return { state: 'open', title: 'Real title' };
				case 2: return { state: 'merged', title: 'Done' };
				case 3: return { state: 'closed' };
				default: throw new Error('not found');
			}
		});
		const all = [1, 2, 3, 4].map(pullRequest);
		const before = summarize(states, all);
		const checked = states.check(all);
		const during = summarize(states, all);
		await checked;
		assert.deepStrictEqual([before, during, summarize(states, all)], [
			{ open: [], unreadable: [], checking: 0, unchecked: 4 },
			{ open: [], unreadable: [], checking: 4, unchecked: 0 },
			{ open: ['Real title'], unreadable: ['Pull request #4'], checking: 0, unchecked: 0 },
		]);
	});

	test('reads are bounded to a few at a time and a limited number until more is asked for', async () => {
		let running = 0, peak = 0, reads = 0;
		const states = create(async () => {
			reads++;
			peak = Math.max(peak, ++running);
			await timeout(0);
			running--;
			return { state: 'open' };
		});
		const all = Array.from({ length: 25 }, (_, index) => pullRequest(index + 1));
		await Promise.all([states.check(all), states.check(all)]);
		const first = [reads, peak, summarize(states, all).unchecked];
		states.allowMore();
		await states.check(all);
		assert.deepStrictEqual([first, [reads, summarize(states, all).unchecked]], [[20, 4, 5], [25, 0]]);
	});

	test('an answer is read again only when old or asked for, and a merged one never', async () => {
		let now = 0;
		const reads: number[] = [];
		const states = create(async number => {
			reads.push(number);
			return { state: number === 1 ? 'merged' : 'open' };
		}, () => now);
		const all = [1, 2].map(pullRequest);
		await states.check(all);
		await states.check(all);
		now = 3 * 60_000;
		await states.check(all);
		await states.check(all, true);
		assert.deepStrictEqual(reads, [1, 2, 2, 2]);
	});

	test('a rate limit stops the rest of the batch', async () => {
		let reads = 0;
		const states = create(async () => {
			reads++;
			throw new CloudProjectPullRequestRateLimitError();
		});
		const all = Array.from({ length: 20 }, (_, index) => pullRequest(index + 1));
		await states.check(all);
		assert.deepStrictEqual([reads, summarize(states, all).unreadable.length], [4, 20]);
	});

	test('the sample data covers open, merged and unreadable pull requests without a title', async () => {
		const reader = new CloudProjectPullRequestMockReader();
		const states = store.add(new CloudProjectPullRequestStates(() => reader));
		const all = getCloudProjectOpenPullRequests((await new CloudProjectOverviewMock().listOutputs('p')).items);
		await states.check(all);
		assert.deepStrictEqual(summarize(states, all), { open: ['Improve keyboard navigation', 'Keep focus after closing the panel'], unreadable: ['Pull request #5'], checking: 0, unchecked: 0 });
	});

	test('pull requests the activity shows as merged are known by address', () => {
		const { sessions } = parseCloudProjectActivity({
			sessions: [
				{ sessionId: 's1', repositoryFullName: 'O/R', item: { kind: 'pullRequest', number: '7', state: 'merged' } },
				{ sessionId: 's2', repositoryId: '12', item: { kind: 'pull_request', number: 8, state: 'Merged' } },
				{ sessionId: 's3', repositoryFullName: 'o/r', item: { kind: 'pullRequest', number: '9', state: 'open' } },
				{ sessionId: 's4', repositoryFullName: 'o/r', item: { kind: 'issue', number: '10', state: 'merged' } },
			],
		});
		assert.deepStrictEqual([...getCloudProjectMergedPullRequests(sessions, [{ repositoryId: '12', fullName: 'o/second' }])], ['https://github.com/o/r/pull/7', 'https://github.com/o/second/pull/8']);
	});
});
