/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProjectInboxEntry, ICloudProjectSessionSummary, parseCloudProjectInboxEntry } from '../../common/cloudProjectsDataModels.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { CloudProjectInboxNewItemTracker, describeCloudProjectInboxSource, getCloudProjectSnoozePresets, groupCloudProjectInboxItems } from '../../common/cloudProjectsInboxPresentation.js';
import { describeCloudProjectWorkerStatus, groupCloudProjectWorkers, isCloudProjectWorkerSectionCollapsed } from '../../common/cloudProjectsWorkersPresentation.js';

function entry(itemId: string, fields: Partial<ICloudProjectInboxEntry> = {}): ICloudProjectInboxEntry {
	return { itemId, kind: 'question', state: 'open', title: itemId, questions: [], choices: [], requestTextComplete: false, answerable: true, actions: [], ...fields };
}

suite('Cloud Projects inbox and workers presentation', () => {

	ensureNoDisposablesAreLeakedInTestSuite();

	test('an unknown source has no name and sample dates are recent', async () => {
		const items = (await new CloudProjectsMockDataClient().listInboxEntries('project-aster', 'open')).items;
		const ages = items.map(item => Date.now() - Date.parse(item.createdAt ?? ''));
		assert.deepStrictEqual({ unknown: describeCloudProjectInboxSource('mystery'), none: describeCloudProjectInboxSource(undefined), recent: ages.every(age => age >= 0 && age < 24 * 3600_000) }, { unknown: undefined, none: undefined, recent: true });
	});

	test('different unknown sources share one group', () => {
		const sections = groupCloudProjectInboxItems([entry('a', { source: 'x1' }), entry('b', { source: 'x2' }), entry('c', { source: 'watch' })], [], 'source', 'newest');
		assert.deepStrictEqual(sections.map(section => section.items.map(item => item.itemId).join(',')).sort(), ['a,b', 'c']);
	});

	test('items are grouped by the chosen field, sorted, and snoozed items come last under Later', () => {
		const open = [
			entry('task', { kind: 'task', repository: 'o/a', createdAt: '2025-01-02T00:00:00Z' }),
			entry('permission', { kind: 'question', requestKind: 'permission', repository: 'o/b', createdAt: '2025-01-01T00:00:00Z' }),
			entry('review', { kind: 'review', createdAt: '2025-01-03T00:00:00Z' }),
		];
		const snoozed = [entry('later', { state: 'snoozed' })];
		const summarize = (groupBy: 'type' | 'repository' | 'none', sortBy: 'priority' | 'newest' | 'oldest') =>
			groupCloudProjectInboxItems(open, snoozed, groupBy, sortBy).map(section => `${section.id}=${section.items.map(item => item.itemId).join(',')}`);
		assert.deepStrictEqual({
			none: summarize('none', 'priority'),
			newest: summarize('none', 'newest'),
			oldest: summarize('none', 'oldest'),
			type: summarize('type', 'priority'),
			repository: summarize('repository', 'newest'),
		}, {
			none: ['all=permission,review,task', 'later=later'],
			newest: ['all=review,task,permission', 'later=later'],
			oldest: ['all=permission,task,review', 'later=later'],
			type: ['type:question=permission', 'type:review=review', 'type:task=task', 'later=later'],
			repository: ['repository:=review', 'repository:o/a=task', 'repository:o/b=permission', 'later=later'],
		});
	});

	test('snooze presets are 1 hour, 18:00 today, 09:00 tomorrow and 09:00 next Monday', () => {
		const format = (date: Date) => `${date.getFullYear()}-${date.getMonth() + 1}-${date.getDate()} ${date.getHours()}:${String(date.getMinutes()).padStart(2, '0')}`;
		// Wednesday 2025-01-15 10:30
		const morning = getCloudProjectSnoozePresets(new Date(2025, 0, 15, 10, 30));
		// Monday 2025-01-13 20:00: later today has passed, and next Monday is a week away.
		const evening = getCloudProjectSnoozePresets(new Date(2025, 0, 13, 20, 0));
		assert.deepStrictEqual({
			morning: morning.map(preset => `${preset.id} ${format(preset.until)}`),
			evening: evening.map(preset => `${preset.id} ${format(preset.until)}`),
		}, {
			morning: ['hour 2025-1-15 11:30', 'later 2025-1-15 18:00', 'tomorrow 2025-1-16 9:00', 'monday 2025-1-20 9:00'],
			evening: ['hour 2025-1-13 21:00', 'tomorrow 2025-1-14 9:00', 'monday 2025-1-20 9:00'],
		});
	});

	test('the first look at the inbox is a silent baseline and later items are reported once', () => {
		const tracker = new CloudProjectInboxNewItemTracker();
		assert.deepStrictEqual([
			tracker.update([{ itemId: 'a' }]),
			tracker.update([{ itemId: 'a' }, { itemId: 'b' }]),
			tracker.update([{ itemId: 'b' }]),
			tracker.update([{ itemId: 'a' }, { itemId: 'b' }]),
		], [[], ['b'], [], []]);
	});

	test('an item takes its repository from its subject link', () => {
		const item = parseCloudProjectInboxEntry({ id: 'i', kind: 'review', state: 'open', links: [{ rel: 'subject', resource: { type: 'pull_request', repository: 'o/r', number: 1, url: 'https://github.com/o/r/pull/1' } }] });
		assert.strictEqual(item?.repository, 'o/r');
	});

	test('status labels follow the service statuses and unknown ones are shown as they are', () => {
		assert.deepStrictEqual(['provisioning', 'working', 'needs_answer', 'auth_required', 'completed', 'failed', 'stopped', 'disconnected', 'novel'].map(status => describeCloudProjectWorkerStatus({ status })),
			['Starting', 'Running', 'Waiting for an Answer', 'Needs Sign-in', 'Completed', 'Failed', 'Stopped', 'Idle', 'novel']);
	});

	test('workers go to sections; quiet, old or superseded ones go to Older', () => {
		const now = Date.parse('2025-01-20T12:00:00Z');
		const hoursAgo = (hours: number) => new Date(now - hours * 3600 * 1000).toISOString();
		const worker = (sessionId: string, status: string, updatedAt: string): ICloudProjectSessionSummary => ({ sessionId, status, updatedAt });
		const sections = groupCloudProjectWorkers([
			worker('run', 'running', hoursAgo(5)),
			worker('ask', 'needs_answer', hoursAgo(2)),
			worker('fresh-fail', 'failed', hoursAgo(0.25)),
			worker('stale-fail', 'failed', hoursAgo(80)),
			worker('superseded', 'failed', hoursAgo(10)),
			worker('done', 'completed', hoursAgo(0.5)),
			worker('quiet', 'idle', hoursAgo(3)),
		], now);
		assert.deepStrictEqual(sections.map(section => `${section.id}${section.collapsed ? '*' : ''}=${section.workers.map(w => w.sessionId).join(',')}`), [
			'working=run',
			'needsInput=ask',
			'failed=fresh-fail',
			'done=done',
			'older*=quiet,superseded,stale-fail',
		]);
	});

	test('the Older section opens when it is the only one, and the person\'s fold wins', () => {
		const now = Date.parse('2025-01-20T12:00:00Z');
		const idle = (id: string): ICloudProjectSessionSummary => ({ sessionId: id, status: 'idle', updatedAt: new Date(now - 5 * 3600 * 1000).toISOString() });
		const onlyOlder = groupCloudProjectWorkers([idle('a')], now);
		const withRunning = groupCloudProjectWorkers([idle('a'), { sessionId: 'r', status: 'running', updatedAt: new Date(now).toISOString() }], now);
		const older = (sections: typeof onlyOlder) => sections.find(section => section.id === 'older')!;
		assert.deepStrictEqual({
			only: isCloudProjectWorkerSectionCollapsed(older(onlyOlder), onlyOlder, undefined),
			others: isCloudProjectWorkerSectionCollapsed(older(withRunning), withRunning, undefined),
			foldedByUser: isCloudProjectWorkerSectionCollapsed(older(onlyOlder), onlyOlder, true),
			openedByUser: isCloudProjectWorkerSectionCollapsed(older(withRunning), withRunning, false),
			label: older(onlyOlder).label,
		}, { only: false, others: true, foldedByUser: true, openedByUser: false, label: 'Older' });
	});
});
