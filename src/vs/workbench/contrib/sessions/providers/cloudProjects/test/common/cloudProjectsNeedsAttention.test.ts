/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProject } from '../../common/cloudProjects.js';
import { buildCloudProjectsNeedsAttention, getCloudProjectOpenPullRequests, getCloudProjectsPartialNotice } from '../../common/cloudProjectsNeedsAttention.js';
import { ICloudProjectOutput } from '../../common/cloudProjectsOverviewTypes.js';

function project(projectId: string, name: string, orchestrator = false): ICloudProject {
	return { projectId, name, createdAt: '', updatedAt: '', orchestrator, repositories: { mode: 'selected', repositories: [] } };
}

function output(id: string, action: string, url: string, createdAt: string): ICloudProjectOutput {
	return { id, kind: 'pullRequest', action, text: id, createdAt, links: [{ kind: 'pullRequest', url }] };
}

suite('Cloud Projects needs attention and open pull requests', () => {

	ensureNoDisposablesAreLeakedInTestSuite();

	test('projects with open items come first by count; orchestrator projects and empty ones are left out and unknown ones are counted', () => {
		const result = buildCloudProjectsNeedsAttention(
			{ projects: [{ projectId: 'a', open: 1, snoozed: 0, version: '1' }, { projectId: 'b', open: 3, snoozed: 2, version: '1' }, { projectId: 'o', open: 9, snoozed: 0, version: '1' }, { projectId: 'z', open: 4, snoozed: 0, version: '1' }, { projectId: 'c', open: 0, snoozed: 5, version: '1' }] },
			[project('a', 'Alpha'), project('b', 'Beta'), project('o', 'Hidden', true), project('c', 'Gamma')]);
		assert.deepStrictEqual({ rows: result.rows.map(row => `${row.project.name}:${row.open}/${row.snoozed}`), unknownProjects: result.unknownProjects }, { rows: ['Beta:3/2', 'Alpha:1/0'], unknownProjects: 1 });
	});

	test('open pull requests follow the newest action, keep only GitHub https pull request links and sort newest first', () => {
		const open = getCloudProjectOpenPullRequests([
			output('o1', 'opened', 'https://github.com/o/r/pull/1', '2025-01-01T00:00:00Z'),
			output('m1', 'merged', 'https://github.com/o/r/pull/1', '2025-01-03T00:00:00Z'),
			output('o2', 'opened', 'https://github.com/o/r/pull/2', '2025-01-02T00:00:00Z'),
			output('o3', 'opened', 'https://github.com/o/r/pull/3', '2025-01-04T00:00:00Z'),
			output('c3', 'commented', 'https://github.com/o/r/pull/3', '2025-01-05T00:00:00Z'),
			output('x', 'opened', 'http://github.com/o/r/pull/4', '2025-01-06T00:00:00Z'),
			output('y', 'opened', 'https://evil.example/o/r/pull/5', '2025-01-06T00:00:00Z'),
			output('i', 'opened', 'https://github.com/o/r/issues/6', '2025-01-06T00:00:00Z'),
		]);
		assert.deepStrictEqual(open.map(pull => [pull.url, pull.lastAction]), [['https://github.com/o/r/pull/3', 'commented'], ['https://github.com/o/r/pull/2', 'opened']]);
	});

	test('the output listed first wins ties and missing times, and a dated output beats an undated one', () => {
		const open = getCloudProjectOpenPullRequests([
			output('m1', 'merged', 'https://github.com/o/r/pull/1', '2025-01-01T00:00:00Z'),
			output('o1', 'opened', 'https://github.com/o/r/pull/1', '2025-01-01T00:00:00Z'),
			{ ...output('m2', 'merged', 'https://github.com/o/r/pull/2', ''), createdAt: undefined },
			{ ...output('o2', 'opened', 'https://github.com/o/r/pull/2', ''), createdAt: undefined },
			{ ...output('u3', 'opened', 'https://github.com/o/r/pull/3', ''), createdAt: undefined },
			output('m3', 'merged', 'https://github.com/o/r/pull/3', '2025-01-01T00:00:00Z'),
		]);
		assert.deepStrictEqual(open.map(pull => pull.url), []);
	});

	test('a trailing slash and different letter case are one pull request', () => {
		const open = getCloudProjectOpenPullRequests([
			output('a', 'opened', 'https://github.com/Owner/Repo/pull/7/', '2025-01-02T00:00:00Z'),
			output('b', 'opened', 'https://github.com/owner/repo/pull/7', '2025-01-01T00:00:00Z'),
		]);
		assert.deepStrictEqual(open.map(pull => pull.url), ['https://github.com/owner/repo/pull/7']);
	});

	test('a partial list gets a notice and a complete one does not', () => {
		assert.deepStrictEqual([getCloudProjectsPartialNotice({ hasMore: false }), !!getCloudProjectsPartialNotice({ hasMore: true }), !!getCloudProjectsPartialNotice({ hasMore: false, failed: true })], [undefined, true, true]);
	});
});
