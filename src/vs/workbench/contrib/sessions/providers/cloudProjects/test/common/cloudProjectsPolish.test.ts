/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProject } from '../../common/cloudProjects.js';
import { CloudProjectCondition } from '../../common/cloudProjectsModel.js';
import { CloudProjectAutomationsMock } from '../../common/cloudProjectsAutomationsMock.js';
import { CloudProjectOverviewMock } from '../../common/cloudProjectsOverviewMock.js';
import { CloudProjectsOverviewModel } from '../../common/cloudProjectsOverviewModel.js';
import { getCloudProjectAutomationRunningText, getCloudProjectAutomationStrip, getCloudProjectWaitingExplanation } from '../../common/cloudProjectsOverviewPresentation.js';
import { parseCloudProjectAutomation } from '../../common/cloudProjectsAutomationsTypes.js';
import { getCloudProjectActivityRows, getCloudProjectAutomationName, parseCloudProjectActivity } from '../../common/cloudProjectsActivity.js';
import { CloudProjectsMockChatBackend } from '../../common/cloudProjectsChatMock.js';
import { CloudProjectsCommandKind } from '../../common/cloudProjectsChat.js';
import { getCloudProjectSessionTabTitle } from '../../common/cloudProjectsWorkersPresentation.js';
import { describeCloudProjectFilesLoaded, describeCloudProjectPreviewLabel, describeCloudProjectInboxCount, describeCloudProjectRowAction, joinCloudProjectAriaLabel } from '../../common/cloudProjectsAccessibility.js';
import { describeCloudProjectOutputAction, parseCloudProjectCapacity, getCloudProjectChartDays, getCloudProjectCountLines, getCloudProjectLinkLabel, parseCloudProjectOutputCounts, parseCloudProjectState } from '../../common/cloudProjectsOverviewTypes.js';

const testProject: ICloudProject = {
	projectId: 'project-1', name: 'Aster', createdAt: '2025-01-01T00:00:00Z', updatedAt: '2025-01-01T00:00:00Z',
	repositories: { mode: 'selected', repositories: [] }, coordinator: { sessionId: 'coordinator-1' },
};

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

	test('a chart bucket with a total uses it alone and else sums', () => {
		const counts = parseCloudProjectOutputCounts({
			aggregation: {
				buckets: [
					{ start: '2025-01-02T01:00:00', counts: { total: 5, opened: 3, merged: 2 } },
					{ start: '2025-01-03T01:00:00', counts: { opened: 3, merged: 2 } },
				]
			}
		});
		assert.deepStrictEqual(getCloudProjectChartDays(counts), [{ date: '2025-01-02', outputs: 5 }, { date: '2025-01-03', outputs: 5 }]);
	});

	test('an open item says "Opened" only when an output shows the session opened it', () => {
		const { sessions } = parseCloudProjectActivity({ sessions: [{ sessionId: 's1', title: 'Look', status: 'completed', item: { kind: 'issue', number: '3', state: 'open' } }] });
		assert.deepStrictEqual(
			[getCloudProjectActivityRows(sessions)[0].detail, getCloudProjectActivityRows(sessions, new Set(['s1']))[0].detail],
			['Completed · #3', 'Opened · #3']);
	});

	test('waiting is explained in words and never with a raw code', () => {
		const capacity = parseCloudProjectCapacity({ totals: { waiting: 2 }, repositories: [{ backlog: { items: [{ reason: 'project_worker_limit' }, { reason: 'x_new_reason' }] } }] });
		assert.deepStrictEqual([
			getCloudProjectWaitingExplanation(CloudProjectCondition.Ready, undefined, capacity),
			getCloudProjectWaitingExplanation(CloudProjectCondition.Ready, undefined, parseCloudProjectCapacity({ totals: { waiting: 1 }, repositories: [{ backlog: { items: [{ reason: 'x_new_reason' }] } }] })),
			getCloudProjectWaitingExplanation(CloudProjectCondition.Ready, undefined, parseCloudProjectCapacity({})),
			getCloudProjectWaitingExplanation(CloudProjectCondition.Stopped, undefined, undefined),
		], [
			'Work is waiting to start: This project is at its session limit.',
			'Some work is waiting to start.',
			undefined,
			'Work is not starting because this project is stopped.',
		]);
	});

	test('a limit that is reached is explained only when something waits', () => {
		const atLimit = { ownerConcurrency: { limit: 2, inUse: 2 } };
		assert.deepStrictEqual([
			getCloudProjectWaitingExplanation(CloudProjectCondition.Ready, undefined, parseCloudProjectCapacity(atLimit)),
			getCloudProjectWaitingExplanation(CloudProjectCondition.Ready, undefined, parseCloudProjectCapacity({ ...atLimit, totals: { waiting: 1 } })),
		], [undefined, 'Work is waiting to start: All your sessions are in use.']);
	});

	test('a running automation says it is running once', () => {
		const automation = parseCloudProjectAutomation({ id: 'a', repositoryId: 7, name: 'x', activeRuns: { running: 1, complete: true }, lastRun: { state: 'running' } })!;
		const [row] = getCloudProjectAutomationStrip([automation]);
		assert.deepStrictEqual({ lastRun: row.lastRun, hasRun: row.hasRun }, { lastRun: undefined, hasRun: true });
	});

	test('a failing project selection keeps the last list and never shows every automation', async () => {
		const provider = new CloudProjectAutomationsMock();
		let fail = false;
		const original = provider.getProjectSelection?.bind(provider);
		Object.assign(provider, { getProjectSelection: (id: string) => fail ? Promise.reject(new Error('no')) : original!(id) });
		const model = new CloudProjectsOverviewModel(new CloudProjectOverviewMock(), testProject, provider);
		await model.refresh();
		const before = model.automations;
		fail = true;
		await model.refresh();
		const kept = model.automations === before && !model.automationsFailed;
		const fresh = new CloudProjectsOverviewModel(new CloudProjectOverviewMock(), testProject, provider);
		await fresh.refresh();
		const result = { kept, none: fresh.automations, failed: fresh.automationsFailed };
		model.dispose();
		fresh.dispose();
		assert.deepStrictEqual(result, { kept: true, none: undefined, failed: true });
	});

	test('the automations strip reads activeRuns.complete as a boolean and shows last results', () => {
		const automation = parseCloudProjectAutomation({ id: 'a', repositoryId: 7, name: 'Factory sweep', enabled: true, activeRuns: { running: 1, queued: 0, complete: true }, lastRun: { state: 'completed', outcome: 'failed' } })!;
		assert.strictEqual(automation.activeRuns.complete, true);
		const [row] = getCloudProjectAutomationStrip([automation]);
		assert.deepStrictEqual({ name: row.name, enabled: row.enabled, running: row.running, lastRun: row.lastRun }, { name: 'Sweep', enabled: true, running: 1, lastRun: 'Failed' });
	});

	test('an incomplete running count never reads as nothing running', () => {
		const texts = [
			{ running: 0, runningComplete: true },
			{ running: 2, runningComplete: true },
			{ running: 2, runningComplete: false },
			{ running: 0, runningComplete: false },
		].map(getCloudProjectAutomationRunningText);
		assert.deepStrictEqual(texts, [undefined, '2 running now', 'At least 2 running now', 'Running count unknown']);
		const automation = parseCloudProjectAutomation({ id: 'a', repositoryId: 7, name: 'x', activeRuns: { running: 0, complete: false } })!;
		assert.strictEqual(getCloudProjectAutomationStrip([automation])[0].runningComplete, false);
	});

	test('a poll does not fire when only observedAt moves', async () => {
		const model = new CloudProjectsOverviewModel(Object.assign(new CloudProjectOverviewMock(), {
			async getActivity() { return parseCloudProjectActivity({ observedAt: String(Math.random()), sessions: [{ sessionId: 's', title: 'T', status: 'working' }] }); },
		}), testProject, new CloudProjectAutomationsMock());
		await model.refresh();
		let changes = 0;
		const listener = model.onDidChange(() => changes++);
		await model.poll();
		await model.poll();
		listener.dispose();
		model.dispose();
		assert.strictEqual(changes, 0);
	});

	test('a poll fires when a row is edited', async () => {
		let title = 'T';
		const model = new CloudProjectsOverviewModel(Object.assign(new CloudProjectOverviewMock(), {
			async getActivity() { return parseCloudProjectActivity({ observedAt: String(Math.random()), sessions: [{ sessionId: 's', title, status: 'working' }] }); },
		}), testProject, new CloudProjectAutomationsMock());
		await model.refresh();
		let changes = 0;
		const listener = model.onDidChange(() => changes++);
		title = 'Edited';
		await model.poll();
		listener.dispose();
		model.dispose();
		assert.strictEqual(changes, 1);
	});

	test('automations are read again on a poll only when the digest changed or two minutes passed', async () => {
		const provider = new CloudProjectAutomationsMock();
		let reads = 0;
		const list = provider.listAutomations.bind(provider);
		Object.assign(provider, { listAutomations: (ids: readonly string[]) => { reads++; return list(ids); } });
		const realNow = Date.now;
		let now = 1_000_000;
		Date.now = () => now;
		const model = new CloudProjectsOverviewModel(new CloudProjectOverviewMock(), testProject, provider);
		try {
			await model.refresh();
			await model.poll();
			const settled = reads;
			now += 60_000;
			await model.poll();
			const withinInterval = reads - settled;
			now += 61_000;
			await model.poll();
			const afterInterval = reads - settled;
			await model.refresh();
			assert.deepStrictEqual({ withinInterval, afterInterval, refreshReads: reads - settled - 1 }, { withinInterval: 0, afterInterval: 1, refreshReads: 1 });
		} finally {
			Date.now = realNow;
			model.dispose();
		}
	});

	test('counts use readable kinds and plurals, and the parts add up to the total', () => {
		assert.deepStrictEqual(getCloudProjectCountLines({
			total: 6,
			byKindAction: [
				{ kind: 'pullRequest', action: 'opened', outputs: 1 },
				{ kind: 'pull_request', action: 'merged', outputs: 2 },
				{ kind: 'designDoc', action: 'shipped', outputs: 1 },
			],
		}), ['Pull request opened: 1', 'Pull requests merged: 2', 'Design doc shipped: 1', 'Other outputs: 2']);
		assert.deepStrictEqual(getCloudProjectCountLines({ total: 1, byKindAction: [{ kind: 'unknown', action: 'unknown', outputs: 1 }] }), ['Other: 1']);
	});

	test('a link without a title reads as the item, not as an address', () => {
		assert.deepStrictEqual([
			getCloudProjectLinkLabel('https://github.com/octo/aster-editor/pull/42'),
			getCloudProjectLinkLabel('https://github.com/octo/aster-editor/issues/7'),
			getCloudProjectLinkLabel('https://github.com/octo/aster-editor/pull/42', 'Improve it'),
			getCloudProjectLinkLabel('https://github.com/octo'),
		], ['Pull request #42', 'Issue #7', 'Improve it', 'https://github.com/octo']);
	});

	test('the sample data is dated relative to the injected clock', async () => {
		const now = Date.parse('2030-06-01T12:00:00Z');
		const mock = new CloudProjectOverviewMock(() => now);
		const page = await mock.listOutputs('p');
		const files = await mock.listArtifacts('p');
		assert.deepStrictEqual([page.items.map(item => item.createdAt), files.items.map(file => file.createdAt)], [
			['2030-06-01T11:10:00.000Z', '2030-06-01T11:20:00.000Z', '2030-06-01T11:30:00.000Z', '2030-06-01T11:35:00.000Z', '2030-06-01T10:30:00.000Z', '2030-06-01T09:00:00.000Z', '2030-06-01T08:40:00.000Z'],
			['2030-06-01T11:30:00.000Z', '2030-06-01T11:35:00.000Z', '2030-06-01T11:40:00.000Z', '2030-06-01T11:45:00.000Z'],
		]);
	});

	test('row labels carry the states that are otherwise only visual', () => {
		assert.deepStrictEqual([
			joinCloudProjectAriaLabel('Aster', 'Stopped'),
			joinCloudProjectAriaLabel('Aster', undefined, ''),
			joinCloudProjectAriaLabel('Inbox', describeCloudProjectInboxCount(1)),
			joinCloudProjectAriaLabel('Inbox', describeCloudProjectInboxCount(3)),
			joinCloudProjectAriaLabel('Inbox', describeCloudProjectInboxCount(0)),
			joinCloudProjectAriaLabel('Could not load', describeCloudProjectRowAction('retry')),
			describeCloudProjectRowAction('createProject'),
			describeCloudProjectRowAction(undefined),
		], ['Aster, Stopped', 'Aster', 'Inbox, 1 item needs attention', 'Inbox, 3 items need attention', 'Inbox', 'Could not load, press Enter to retry', 'press Enter to create a project', undefined]);
	});

	test('the library names its preview and announces more files only when they were added', () => {
		assert.deepStrictEqual([
			describeCloudProjectPreviewLabel('notes.md'),
			describeCloudProjectPreviewLabel(undefined),
			describeCloudProjectFilesLoaded(undefined, 5),
			describeCloudProjectFilesLoaded(5, 5),
			describeCloudProjectFilesLoaded(5, 6),
			describeCloudProjectFilesLoaded(5, 15),
		], ['Preview of notes.md', 'Preview', undefined, undefined, '1 more file loaded', '10 more files loaded']);
	});

	test('a worker tab is named after the worker when its name is known', () => {
		assert.deepStrictEqual([
			getCloudProjectSessionTabTitle('Review worker', 'Aster'),
			getCloudProjectSessionTabTitle('  Review \n worker ', 'Aster'),
			getCloudProjectSessionTabTitle(undefined, 'Aster'),
			getCloudProjectSessionTabTitle('   ', 'Aster'),
		], ['Review worker', 'Review worker', 'Aster', 'Aster']);
	});

	test('the sample coordinator answers a sent message after a delay, labelled as a sample', async () => {
		let now = 1_000_000;
		const backend = new CloudProjectsMockChatBackend(() => now);
		const replies = async () => (await backend.getSnapshot('session-coordinator'))!.session.messages.filter(message => message.id.startsWith('sample-reply-')).map(message => [message.id, message.role, message.text]);
		await backend.sendCommand('session-coordinator', { commandId: 'c1', kind: CloudProjectsCommandKind.Send, payload: { text: 'Hello' } });
		await backend.sendCommand('session-coordinator', { commandId: 'c2', kind: CloudProjectsCommandKind.Cancel, payload: {} });
		const before = await replies();
		now += 2000;
		assert.deepStrictEqual([before, await replies()], [[], [['sample-reply-c1', 'assistant', 'This is a sample reply. The coordinator isn\'t connected, so nothing was sent.']]]);
	});
});
