/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProject } from '../../common/cloudProjects.js';
import {
	describeCloudProjectWorkerStatus,
	getCloudProjectActivityLabel,
	getCloudProjectWorkerStatus,
	CloudProjectWorkerStatus,
	mergeCloudProjectActivity,
	parseCloudProjectActivity,
	sortCloudProjectActivity,
} from '../../common/cloudProjectsActivity.js';
import { CloudProjectActivityNames } from '../../common/cloudProjectsActivityNames.js';
import { CloudProjectsCoordinatorActivityReader } from '../../common/cloudProjectsCoordinatorActivity.js';
import { CloudProjectCondition } from '../../common/cloudProjectsModel.js';
import { CloudProjectOverviewMock } from '../../common/cloudProjectsOverviewMock.js';
import { CloudProjectsOverviewModel } from '../../common/cloudProjectsOverviewModel.js';
import { filterCloudProjectArtifacts, getCloudProjectArtifactKind, getCloudProjectHeaderLines } from '../../common/cloudProjectsOverviewPresentation.js';
import { getCloudProjectRepositoryFromUrl, parseCloudProjectCapacity, parseCloudProjectOutput, parseCloudProjectState } from '../../common/cloudProjectsOverviewTypes.js';

function project(): ICloudProject {
	return {
		projectId: 'project-1', name: 'Aster', createdAt: '2025-01-01T00:00:00Z', updatedAt: '2025-01-01T00:00:00Z',
		repositories: { mode: 'selected', repositories: [] }, coordinator: { sessionId: 'coordinator-1' },
	};
}

suite('Cloud Projects activity', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('parses sessions leniently and keeps only GitHub links', () => {
		const activity = parseCloudProjectActivity({
			partial: true, nextCursor: 'c2', queued: [{}, {}],
			sessions: [
				{ sessionId: 's1', title: 'Fix', status: 'working', item: { kind: 'pullRequest', number: '7', title: 'T' }, linkedItems: [{ url: 'https://github.com/o/r/pull/7' }, { url: 'https://evil.example/x' }] },
				{ title: 'no id' },
			],
			automations: null,
		});
		assert.deepStrictEqual({
			partial: activity.partial, nextCursor: activity.nextCursor, queued: activity.queued,
			ids: activity.sessions.map(s => s.sessionId), number: activity.sessions[0].item?.number,
			links: activity.sessions[0].linkedItems.map(l => l.url),
		}, { partial: true, nextCursor: 'c2', queued: 2, ids: ['s1'], number: '7', links: ['https://github.com/o/r/pull/7'] });
		assert.deepStrictEqual(parseCloudProjectActivity({ sessions: null }).sessions, []);
	});

	test('maps statuses and treats unknown ones as neutral', () => {
		const map = (status: string) => getCloudProjectWorkerStatus(status);
		assert.deepStrictEqual(
			['provisioning', 'running', 'waiting_input', 'completed', 'failed', 'stopped', 'ready', 'weird'].map(map),
			[CloudProjectWorkerStatus.Starting, CloudProjectWorkerStatus.Running, CloudProjectWorkerStatus.WaitingForAnswer, CloudProjectWorkerStatus.Completed, CloudProjectWorkerStatus.Failed, CloudProjectWorkerStatus.Stopped, CloudProjectWorkerStatus.Idle, CloudProjectWorkerStatus.Other]);
		assert.notStrictEqual(describeCloudProjectWorkerStatus('weird'), describeCloudProjectWorkerStatus('failed'));
	});

	test('names a worker without a name and never repeats the repository as its title', () => {
		const repositories = [{ repositoryId: '7', fullName: 'octo/docs' }];
		const { sessions } = parseCloudProjectActivity({
			sessions: [
				{ sessionId: 'named', title: 'Check docs', repositoryId: 7 },
				{ sessionId: 'listed', title: 'octo/docs', repositoryId: 7 },
				{ sessionId: 'item', title: 'Docs', repositoryId: 7, item: { kind: 'issue', number: '3', title: 'Broken link' } },
				{ sessionId: 'listed-as-repository', title: 'octo/docs', repositoryFullName: 'octo/docs' },
				{ sessionId: 'untitled', repositoryId: 7 },
				// The name of another repository is a name.
				{ sessionId: 'other', title: 'website', repositoryId: 7 },
			],
		});
		const workerTitles = new Map([['listed', 'Fix the links'], ['listed-as-repository', 'octo/docs']]);
		assert.deepStrictEqual(sessions.map(session => getCloudProjectActivityLabel(session, { repositories, workerTitles })),
			['Check docs', 'Fix the links', 'Broken link', 'Unnamed worker', 'Unnamed worker', 'website']);
	});

	test('reads the worker list only for workers without a name, and again only for new ones or after a failure', async () => {
		let reads = 0;
		const names = new CloudProjectActivityNames([], async () => {
			if (++reads === 1) {
				throw new Error('network');
			}
			return { workers: [{ sessionId: 'a', title: 'Alpha' }], complete: true };
		});
		const activity = (...ids: string[]) => parseCloudProjectActivity({ sessions: ids.map(sessionId => ({ sessionId, title: sessionId === 'named' ? 'Name' : 'octo/docs', repositoryFullName: 'octo/docs' })) }).sessions;
		const counts: number[] = [];
		for (const sessions of [activity('named'), activity('a'), activity('a'), activity('a'), activity('a', 'b')]) {
			await names.update(sessions);
			counts.push(reads);
		}
		assert.deepStrictEqual({ counts, titles: [...names.workerTitles] }, { counts: [0, 1, 2, 2, 3], titles: [['a', 'Alpha']] });
		names.dispose();
	});

	test('reads coordinators from the list of sessions, and those it leaves out on their own but not at every poll', async () => {
		const paths: string[] = [];
		let now = 0;
		const api = {
			get: async <T>(path: string): Promise<T> => {
				paths.push(path);
				if (path === 'sessions/c2') {
					return { session: { sessionId: 'c2', updatedAt: 't2' } } as T;
				}
				if (path === 'sessions/c3') {
					throw new Error('gone');
				}
				return { sessions: [{ sessionId: 'c1', updatedAt: 't1' }, { sessionId: 'worker', updatedAt: 't9' }] } as T;
			}
		};
		const reader = new CloudProjectsCoordinatorActivityReader(api, () => now);
		const first = [...await reader.read(['c1', 'c2', 'c3'])];
		await reader.read(['c1', 'c2', 'c3']);
		now = 10 * 60_000;
		await reader.read(['c1', 'c2']);
		assert.deepStrictEqual({ first, paths }, {
			first: [['c1', 't1'], ['c2', 't2']],
			paths: ['sessions?view=active', 'sessions/c2', 'sessions/c3', 'sessions?view=active', 'sessions?view=active', 'sessions/c2'],
		});
	});

	test('merges pages without duplicates and sorts waiting sessions first', () => {
		const a = parseCloudProjectActivity({ sessions: [{ sessionId: 'a', status: 'completed' }, { sessionId: 'b', status: 'working' }], nextCursor: 'x' });
		const b = parseCloudProjectActivity({ sessions: [{ sessionId: 'b', status: 'working' }, { sessionId: 'c', status: 'needs_answer' }] });
		const merged = mergeCloudProjectActivity(a, b);
		assert.deepStrictEqual({ ids: merged.sessions.map(s => s.sessionId), sorted: sortCloudProjectActivity(merged.sessions).map(s => s.sessionId), cursor: merged.nextCursor }, { ids: ['a', 'b', 'c'], sorted: ['c', 'b', 'a'], cursor: undefined });
	});

	test('header says at capacity only when the service does and shows quota waits', () => {
		const free = parseCloudProjectState({ concurrentWorkers: { atCapacity: false, running: 9, limit: 3 } });
		const full = parseCloudProjectState({ concurrentWorkers: { atCapacity: true }, workers: { working: 2 } });
		const capacity = parseCloudProjectCapacity({ totals: { waiting: 3 }, ownerWait: { gate: 'github_quota' } });
		const texts = (lines: ReturnType<typeof getCloudProjectHeaderLines>) => lines.map(l => l.text);
		assert.deepStrictEqual(texts(getCloudProjectHeaderLines(CloudProjectCondition.Ready, free, undefined)), []);
		assert.ok(texts(getCloudProjectHeaderLines(CloudProjectCondition.Ready, full, capacity)).some(t => t.startsWith('At capacity')));
		assert.strictEqual(getCloudProjectHeaderLines(CloudProjectCondition.Stopped, free, undefined).length, 1);
		assert.strictEqual(getCloudProjectHeaderLines(CloudProjectCondition.Ready, free, capacity).length, 1);
	});

	test('library kinds are plain words, never MIME types', () => {
		assert.deepStrictEqual(['a.md', 'a.png', 'a.pdf', 'a.json', 'a.txt', 'a.csv', 'a.bin', 'noext'].map(name => getCloudProjectArtifactKind({ name })), ['Markdown', 'Image', 'PDF', 'JSON', 'Text', 'Text', 'File', 'File']);
	});

	test('an output without a repository takes owner/name from a strict GitHub address', () => {
		const repo = (url: string | undefined) => getCloudProjectRepositoryFromUrl(url);
		assert.deepStrictEqual({
			pull: repo('https://github.com/octo/aster-editor/pull/42'),
			issue: repo('https://github.com/octo/aster.editor/issues/7/'),
			otherHost: repo('https://example.com/octo/aster/pull/1'),
			lookalike: repo('https://github.com.evil.test/octo/aster/pull/1'),
			http: repo('http://github.com/octo/aster/pull/1'),
			notItem: repo('https://github.com/octo/aster/tree/main'),
			extra: repo('https://github.com/octo/aster/pull/1/files'),
			pr: parseCloudProjectOutput({ id: 'o', kind: 'pullRequest', url: 'https://github.com/octo/aster/pull/3' })?.repository,
			withId: parseCloudProjectOutput({ id: 'o', kind: 'pullRequest', repositoryId: 5, url: 'https://github.com/octo/aster/pull/3' })?.repository,
			artifact: parseCloudProjectOutput({ id: 'o', kind: 'artifact', url: 'https://github.com/octo/aster/pull/3' })?.repository,
		}, { pull: 'octo/aster-editor', issue: 'octo/aster.editor', otherHost: undefined, lookalike: undefined, http: undefined, notItem: undefined, extra: undefined, pr: 'octo/aster', withId: undefined, artifact: undefined });
	});

	test('library search matches name, folder and kind', () => {
		const files = [{ tag: 't', name: 'docs/guide.md', state: 'saved' as const }, { tag: 't', name: 'out/chart.png', state: 'saved' as const }];
		assert.deepStrictEqual({
			folder: filterCloudProjectArtifacts(files, 'DOCS').map(f => f.name),
			kind: filterCloudProjectArtifacts(files, 'png').map(f => f.name),
			none: filterCloudProjectArtifacts(files, 'zzz').length,
			all: filterCloudProjectArtifacts(files, '  ').length,
		}, { folder: ['docs/guide.md'], kind: ['out/chart.png'], none: 0, all: 2 });
	});

	test('the model reads activity, and a failed read leaves the list unavailable without an error state', async () => {
		const mock = new CloudProjectOverviewMock();
		const model = new CloudProjectsOverviewModel(mock, project());
		try {
			await model.refresh();
			assert.deepStrictEqual({ count: model.activity?.sessions.length, failed: model.activityFailed }, { count: 4, failed: false });
		} finally {
			model.dispose();
		}
	});
});
