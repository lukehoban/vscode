/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProject } from '../../common/cloudProjects.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { ICloudProjectsDataProvider } from '../../common/cloudProjectsDataClient.js';
import { ICloudProjectActivityRow, ICloudProjectLibraryItem, ICloudProjectsPage } from '../../common/cloudProjectsDataModels.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { CloudProjectsLibraryModel, CloudProjectsOverviewModel } from '../../common/cloudProjectsOverviewModel.js';
import { CloudProjectsListStatus } from '../../common/cloudProjectsPagedModel.js';

function project(overrides: Partial<ICloudProject> = {}): ICloudProject {
	return {
		projectId: 'project-1', name: 'Aster', createdAt: '2025-01-01T00:00:00Z', updatedAt: '2025-01-01T00:00:00Z',
		repositories: { mode: 'selected', repositories: [] }, coordinator: { sessionId: 'coordinator-1' }, ...overrides,
	};
}

function row(id: string, links: ICloudProjectActivityRow['links'] = []): ICloudProjectActivityRow {
	return { activityId: id, text: id, links };
}

/** An activity source that serves the given pages keyed by cursor and records every request. */
function activityProvider(pages: Record<string, ICloudProjectsPage<ICloudProjectActivityRow>>, requests: (string | undefined)[] = []): ICloudProjectsDataProvider {
	return Object.assign(new CloudProjectsMockDataClient(), {
		async listActivityPage(_projectId: string, page: { cursor?: string } = {}) {
			requests.push(page.cursor);
			const result = pages[page.cursor ?? ''];
			if (!result) {
				throw new Error('unexpected cursor');
			}
			return result;
		},
	});
}

suite('Cloud Projects overview and library', () => {

	const store = ensureNoDisposablesAreLeakedInTestSuite();

	test('activity pages on nextCursor and not on the number of rows', async () => {
		const requests: (string | undefined)[] = [];
		const model = store.add(new CloudProjectsOverviewModel(activityProvider({
			'': { items: [], nextCursor: 'a' },
			'a': { items: [row('1'), row('2')], nextCursor: 'b' },
			'b': { items: [row('2'), row('3')] },
		}, requests), project()));

		await model.refresh();
		assert.deepStrictEqual({ items: model.items.length, hasMore: model.hasMore, status: model.status }, { items: 0, hasMore: true, status: CloudProjectsListStatus.Ready });
		await model.loadMore();
		await model.loadMore();
		await model.loadMore();
		assert.deepStrictEqual({ ids: model.items.map(item => item.activityId), hasMore: model.hasMore, requests }, { ids: ['1', '2', '3'], hasMore: false, requests: [undefined, 'a', 'b'] });
	});

	test('a repeated cursor ends the list', async () => {
		const model = store.add(new CloudProjectsOverviewModel(activityProvider({
			'': { items: [row('1')], nextCursor: 'a' },
			'a': { items: [row('2')], nextCursor: 'a' },
		}), project()));
		await model.refresh();
		await model.loadMore();
		assert.deepStrictEqual({ ids: model.items.map(item => item.activityId), hasMore: model.hasMore }, { ids: ['1', '2'], hasMore: false });
	});

	test('linked items are listed once and only for GitHub', async () => {
		const model = store.add(new CloudProjectsOverviewModel(new CloudProjectsMockDataClient(), project()));
		await model.refresh();
		assert.deepStrictEqual(model.linkedItems.map(link => link.url), [
			'https://github.com/octo/aster-editor/pull/42',
			'https://github.com/octo/aster-editor/issues/7',
		]);
	});

	test('failures map to states and retry recovers', async () => {
		let error: Error | undefined = new CloudProjectsApiError('denied', 'forbidden', 403, false);
		const provider = Object.assign(new CloudProjectsMockDataClient(), {
			async listActivityPage() {
				if (error) {
					throw error;
				}
				return { items: [row('1')] };
			},
		});
		const model = store.add(new CloudProjectsOverviewModel(provider, project()));
		const statuses: CloudProjectsListStatus[] = [];
		await model.refresh();
		statuses.push(model.status);
		error = new CloudProjectsApiError('gone', 'not_found', 404, false);
		await model.refresh();
		statuses.push(model.status);
		error = new Error('boom');
		await model.refresh();
		statuses.push(model.status);
		error = undefined;
		await model.refresh();
		statuses.push(model.status);
		assert.deepStrictEqual(statuses, [CloudProjectsListStatus.NoAccess, CloudProjectsListStatus.NotFound, CloudProjectsListStatus.Error, CloudProjectsListStatus.Ready]);
	});

	test('a failed page keeps the loaded rows and can be retried', async () => {
		let fail = true;
		const provider = Object.assign(new CloudProjectsMockDataClient(), {
			async listActivityPage(_projectId: string, page: { cursor?: string } = {}) {
				if (!page.cursor) {
					return { items: [row('1')], nextCursor: 'a' };
				}
				if (fail) {
					throw new Error('boom');
				}
				return { items: [row('2')] };
			},
		});
		const model = store.add(new CloudProjectsOverviewModel(provider, project()));
		await model.refresh();
		await model.loadMore();
		assert.deepStrictEqual({ ids: model.items.map(item => item.activityId), failed: model.loadMoreFailed, hasMore: model.hasMore }, { ids: ['1'], failed: true, hasMore: true });
		fail = false;
		await model.loadMore();
		assert.deepStrictEqual({ ids: model.items.map(item => item.activityId), failed: model.loadMoreFailed }, { ids: ['1', '2'], failed: false });
	});

	test('polling adds newer rows, keeps loaded pages, and is skipped for stopped or pending projects', async () => {
		let newest: ICloudProjectActivityRow[] = [row('2')];
		let reads = 0;
		const provider = Object.assign(new CloudProjectsMockDataClient(), {
			async listActivityPage(_projectId: string, page: { cursor?: string } = {}) {
				reads++;
				return page.cursor ? { items: [row('0')] } : { items: newest, nextCursor: 'a' };
			},
		});
		const model = store.add(new CloudProjectsOverviewModel(provider, project()));
		await model.refresh();
		await model.loadMore();
		newest = [row('3'), row('2')];
		await model.poll();
		assert.deepStrictEqual(model.items.map(item => item.activityId), ['3', '2', '0']);

		for (const idle of [project({ status: 'stopped' }), project({ coordinator: null })]) {
			const before = reads;
			const idleModel = store.add(new CloudProjectsOverviewModel(provider, idle));
			await idleModel.refresh();
			await idleModel.poll();
			assert.strictEqual(reads - before, 1);
		}
	});

	test('library lists outputs and artifacts under distinct keys', async () => {
		const items: ICloudProjectLibraryItem[] = [
			{ id: '1', kind: 'output', title: 'Output' },
			{ id: '1', kind: 'artifact', title: 'Artifact' },
		];
		const model = store.add(new CloudProjectsLibraryModel(Object.assign(new CloudProjectsMockDataClient(), { async listLibraryPage() { return { items }; } }), project()));
		await model.refresh();
		assert.deepStrictEqual(model.items.map(item => item.kind), ['output', 'artifact']);
	});
});
