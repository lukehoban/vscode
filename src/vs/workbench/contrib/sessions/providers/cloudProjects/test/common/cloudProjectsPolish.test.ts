/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { getCloudProjectActivityRows, getCloudProjectAutomationName, parseCloudProjectActivity } from '../../common/cloudProjectsActivity.js';
import { describeCloudProjectOutputAction, getCloudProjectChartDays, parseCloudProjectOutputCounts, parseCloudProjectState } from '../../common/cloudProjectsOverviewTypes.js';

suite('Cloud Projects wording and chart', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('names automations', () => {
		assert.deepStrictEqual(
			['Inbox agent', 'Inbox agent · 1a2b3c4d', 'Factory triage', 'Nightly'].map(getCloudProjectAutomationName),
			['Sorts what needs you', 'Sorts what needs you', 'Triage', 'Nightly']);
	});

	test('describes outcomes and folds runs with nothing to show', () => {
		const { sessions } = parseCloudProjectActivity({
			sessions: [
				{ sessionId: 'a', title: 'PR', status: 'completed', item: { kind: 'pull_request', number: '4', state: 'merged' } },
				{ sessionId: 'b', title: 'PR2', status: 'completed', item: { kind: 'pull_request', number: '5', state: 'closed' } },
				{ sessionId: 'c', title: 'r1', status: 'completed', group: { kind: 'automation', name: 'Factory sweep' } },
				{ sessionId: 'd', title: 'r2', status: 'completed', group: { kind: 'automation', name: 'Factory sweep' } },
				{ sessionId: 'e', title: 'hidden', status: 'completed', group: { kind: 'repository_selection' } },
			],
		});
		const rows = getCloudProjectActivityRows(sessions);
		assert.deepStrictEqual(rows.map(row => row.detail).sort(), ['Closed without merging · #5', 'Completed · Sweep · 2 runs', 'Merged · #4']);
	});

	test('labels output actions and keeps unknown ones as they are', () => {
		assert.deepStrictEqual(['merged', 'zap'].map(describeCloudProjectOutputAction), ['Merged', 'zap']);
	});

	test('accepts usage.day as a date string', () => {
		assert.strictEqual(parseCloudProjectState({ usage: { day: '2025-01-02' } }).usage?.day, '2025-01-02');
	});

	test('groups buckets per day and falls back when unreadable', () => {
		const counts = parseCloudProjectOutputCounts({ aggregation: { totals: { outputs: 3 }, buckets: [{ start: '2025-01-02T12:00:00', counts: { opened: 1, merged: 2 } }, { start: 'bad', counts: { opened: 1 } }] } });
		assert.deepStrictEqual(getCloudProjectChartDays(counts), [{ date: '2025-01-02', outputs: 3 }]);
		assert.strictEqual(getCloudProjectChartDays(parseCloudProjectOutputCounts({ aggregation: { totals: { outputs: 3 } } })), undefined);
	});
});
