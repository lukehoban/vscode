/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProject } from '../../common/cloudProjects.js';
import { CloudProjectsApiClient, type CloudProjectsFetch } from '../../common/cloudProjectsApi.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { CloudProjectOverviewClient, ICloudProjectOverviewProvider } from '../../common/cloudProjectsOverviewClient.js';
import { CloudProjectOverviewMock } from '../../common/cloudProjectsOverviewMock.js';
import { CloudProjectsLibraryModel, CloudProjectsOverviewModel } from '../../common/cloudProjectsOverviewModel.js';
import {
	CLOUD_PROJECTS_MAX_ARTIFACT_BYTES,
	classifyCloudProjectArtifact,
	CloudProjectArtifactPresentation,
	createCloudProjectArtifactContent,
	ICloudProjectReceipt,
	parseCloudProjectArtifactPage,
	parseCloudProjectCapacity,
	parseCloudProjectNeedsYou,
	parseCloudProjectReceiptPage,
} from '../../common/cloudProjectsOverviewTypes.js';
import { CloudProjectsListStatus } from '../../common/cloudProjectsPagedModel.js';
import { cloudProjectsPaths } from '../../common/cloudProjectsPaths.js';

function project(overrides: Partial<ICloudProject> = {}): ICloudProject {
	return {
		projectId: 'project-1', name: 'Aster', createdAt: '2025-01-01T00:00:00Z', updatedAt: '2025-01-01T00:00:00Z',
		repositories: { mode: 'selected', repositories: [] }, coordinator: { sessionId: 'coordinator-1' }, ...overrides,
	};
}

function receipt(id: string, links: ICloudProjectReceipt['links'] = []): ICloudProjectReceipt {
	return { id, kind: 'worker', text: id, links };
}

/** The sample provider with some methods replaced. */
function provider(overrides: Partial<ICloudProjectOverviewProvider>): ICloudProjectOverviewProvider {
	return Object.assign(new CloudProjectOverviewMock(), overrides);
}

function client(respond: (url: string, init: RequestInit | undefined) => Response) {
	const requests: { url: string; method: string; body: string | undefined }[] = [];
	const fetcher: CloudProjectsFetch = async (input, init) => {
		const url = String(input).replace('https://api.github.com/takeoff/api/v1/', '');
		requests.push({ url, method: init?.method ?? 'GET', body: init?.body ? String(init.body) : undefined });
		return respond(url, init);
	};
	return { client: new CloudProjectOverviewClient(new CloudProjectsApiClient(async () => 'token', fetcher)), requests };
}

const png = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0];
const text = (value: string) => new TextEncoder().encode(value);

suite('Cloud Projects overview and library', () => {

	const store = ensureNoDisposablesAreLeakedInTestSuite();

	suite('parsing', () => {

		test('lists that are null or missing are empty, and bad entries are skipped', () => {
			assert.deepStrictEqual({
				receipts: parseCloudProjectReceiptPage({ receipts: null }),
				artifacts: parseCloudProjectArtifactPage(null),
				mixed: parseCloudProjectReceiptPage({ receipts: [{ id: 'a', summary: 'One\u0000', links: null }, 7, { id: 'b', links: [{ url: 'https://github.com/octo/r/pull/1' }, { url: 'javascript:alert(1)' }] }], nextCursor: 'n' }),
			}, {
				receipts: { items: [], nextCursor: undefined },
				artifacts: { items: [], nextCursor: undefined },
				mixed: {
					items: [
						{ id: 'a', kind: 'unknown', text: 'One', createdAt: undefined, sessionId: undefined, links: [] },
						{ id: 'b', kind: 'unknown', text: '', createdAt: undefined, sessionId: undefined, links: [{ kind: 'link', url: 'https://github.com/octo/r/pull/1', title: undefined, number: undefined, repository: undefined }] },
					],
					nextCursor: 'n',
				},
			});
		});

		test('capacity is only atCapacity of concurrentWorkers, and unknown shapes are not at capacity', () => {
			assert.deepStrictEqual([
				parseCloudProjectCapacity({ concurrentWorkers: { running: 3, limit: 3, atCapacity: true } }).atCapacity,
				parseCloudProjectCapacity({ concurrentWorkers: { running: 3, limit: 3 } }).atCapacity,
				parseCloudProjectCapacity(null).atCapacity,
			], [true, false, false]);
		});

		test('the needs-you count comes from the inbox summary of the project', () => {
			assert.deepStrictEqual([
				parseCloudProjectNeedsYou({ projects: [{ projectId: 'a', open: 1 }, { projectId: 'p', open: 4 }] }, 'p'),
				parseCloudProjectNeedsYou({ projects: null }, 'p'),
			], [4, 0]);
		});
	});

	suite('artifact content', () => {

		test('only PNG, JPEG, GIF and WebP are images, and the bytes must agree', () => {
			assert.deepStrictEqual([
				classifyCloudProjectArtifact('image/png', new Uint8Array(png)),
				classifyCloudProjectArtifact('IMAGE/PNG; charset=binary', new Uint8Array(png)),
				classifyCloudProjectArtifact('image/png', text('<svg onload=alert(1)>')),
				classifyCloudProjectArtifact('image/svg+xml', text('<svg/>')),
				classifyCloudProjectArtifact('image/bmp'),
			], [
				CloudProjectArtifactPresentation.Image,
				CloudProjectArtifactPresentation.Image,
				CloudProjectArtifactPresentation.Download,
				CloudProjectArtifactPresentation.Download,
				CloudProjectArtifactPresentation.Download,
			]);
		});

		test('HTML is shown as source, Markdown and text as sanitized text, and unknown types are only saved', () => {
			const html = createCloudProjectArtifactContent(text('<script>alert(1)</script>'), 'text/html');
			const markdown = createCloudProjectArtifactContent(text('# Title\u0000\n'), 'text/markdown; charset=utf-8');
			const json = createCloudProjectArtifactContent(text('{}'), 'application/json');
			const binary = createCloudProjectArtifactContent(text('x'), 'application/x-unknown');
			const svg = createCloudProjectArtifactContent(text('<svg/>'), 'image/svg+xml');
			assert.deepStrictEqual([html, markdown, json, binary, svg].map(content => [content.presentation, content.text]), [
				[CloudProjectArtifactPresentation.HtmlSource, '<script>alert(1)</script>'],
				[CloudProjectArtifactPresentation.Markdown, '# Title\n'],
				[CloudProjectArtifactPresentation.Text, '{}'],
				[CloudProjectArtifactPresentation.Download, undefined],
				[CloudProjectArtifactPresentation.Download, undefined],
			]);
		});

		test('content over the size cap is refused', () => {
			assert.throws(() => createCloudProjectArtifactContent(new Uint8Array(CLOUD_PROJECTS_MAX_ARTIFACT_BYTES + 1), 'text/plain'), RangeError);
			assert.strictEqual(createCloudProjectArtifactContent(new Uint8Array(CLOUD_PROJECTS_MAX_ARTIFACT_BYTES), 'application/octet-stream').bytes.byteLength, CLOUD_PROJECTS_MAX_ARTIFACT_BYTES);
		});

		test('the mock previews text and treats SVG as a download', async () => {
			const mock = new CloudProjectOverviewMock();
			const { items } = await mock.listArtifacts('p');
			const presentations = await Promise.all(items.map(async item => (await mock.downloadArtifact(item)).presentation));
			assert.deepStrictEqual(presentations, [CloudProjectArtifactPresentation.Markdown, CloudProjectArtifactPresentation.HtmlSource, CloudProjectArtifactPresentation.Download]);
		});
	});

	suite('client', () => {

		test('requests use the contract routes, and receipts never send an order with merge', async () => {
			const { client: overview, requests } = client(url => url.startsWith('artifacts') ? new Response('hi', { headers: { 'Content-Type': 'text/plain' } }) : new Response('{}'));
			await overview.getState('p/1');
			await overview.getCapacity('p');
			await overview.getDigest('p', '2025-01-01T00:00:00Z');
			await overview.markLooked('p');
			await overview.downloadArtifact({ tag: 'a b', name: 'n.txt', etag: 'e' });
			assert.deepStrictEqual({
				requests: requests.map(request => `${request.method} ${request.url}${request.body ? ` ${request.body}` : ''}`),
				merge: cloudProjectsPaths.projectReceipts('p', { kind: 'merge', order: 'desc', limit: 5 }),
				other: cloudProjectsPaths.projectReceipts('p', { kind: 'worker', order: 'desc' }),
			}, {
				requests: [
					'GET projects/p%2F1/state',
					'GET projects/p/capacity',
					'GET projects/p/digest?since=2025-01-01T00%3A00%3A00Z',
					'PUT projects/p/looked {}',
					'GET artifacts?tag=a%20b&name=n.txt&etag=e',
				],
				merge: 'projects/p/receipts?kind=merge&limit=5',
				other: 'projects/p/receipts?kind=worker&order=desc',
			});
		});

		test('a download larger than the cap is refused while reading', async () => {
			const chunk = new Uint8Array(CLOUD_PROJECTS_MAX_ARTIFACT_BYTES / 2 + 1);
			const { client: overview } = client(() => new Response(new ReadableStream({
				start(controller) {
					controller.enqueue(chunk);
					controller.enqueue(chunk);
					controller.close();
				},
			}), { headers: { 'Content-Type': 'text/plain' } }));
			await assert.rejects(() => overview.downloadArtifact({ tag: 't', name: 'n' }), (error: CloudProjectsApiError) => error.code === 'content_too_large');
		});

		test('a declared size over the cap is refused before reading', async () => {
			const { client: overview } = client(() => new Response('x', { headers: { 'Content-Length': String(CLOUD_PROJECTS_MAX_ARTIFACT_BYTES + 1) } }));
			await assert.rejects(() => overview.downloadArtifact({ tag: 't', name: 'n' }), (error: CloudProjectsApiError) => error.code === 'content_too_large');
		});
	});

	suite('models', () => {

		test('receipts page on nextCursor and not on the number of rows', async () => {
			const requests: (string | undefined)[] = [];
			const pages: Record<string, { items: ICloudProjectReceipt[]; nextCursor?: string }> = {
				'': { items: [], nextCursor: 'a' },
				'a': { items: [receipt('1'), receipt('2')], nextCursor: 'b' },
				'b': { items: [receipt('2'), receipt('3')] },
			};
			const model = store.add(new CloudProjectsOverviewModel(provider({
				async listReceipts(_projectId, options) {
					requests.push(options?.cursor);
					return pages[options?.cursor ?? ''];
				},
			}), project()));
			await model.refresh();
			assert.deepStrictEqual({ items: model.items.length, hasMore: model.hasMore }, { items: 0, hasMore: true });
			await model.loadMore();
			await model.loadMore();
			assert.deepStrictEqual({ ids: model.items.map(item => item.id), hasMore: model.hasMore, requests }, { ids: ['1', '2', '3'], hasMore: false, requests: [undefined, 'a', 'b'] });
		});

		test('state, capacity, needs-you count and linked items come from the service', async () => {
			const model = store.add(new CloudProjectsOverviewModel(provider({
				async getCapacity() { return { atCapacity: true }; },
				async getNeedsYouCount() { return 3; },
			}), project()));
			await model.refresh();
			assert.deepStrictEqual({
				atCapacity: model.capacity?.atCapacity,
				needsYou: model.needsYou,
				links: model.linkedItems.map(link => link.url),
			}, {
				atCapacity: true,
				needsYou: 3,
				links: ['https://github.com/octo/aster-editor/pull/42', 'https://github.com/octo/aster-editor/issues/7'],
			});
		});

		test('opening the overview marks it as looked at once it is shown', async () => {
			const looked: string[] = [];
			const model = store.add(new CloudProjectsOverviewModel(provider({ async markLooked(projectId) { looked.push(projectId); } }), project()));
			await model.refresh();
			assert.deepStrictEqual(looked, ['project-1']);
		});

		test('a failing summary does not fail the list', async () => {
			const model = store.add(new CloudProjectsOverviewModel(provider({
				async getState() { throw new Error('boom'); },
				async getNeedsYouCount() { throw new Error('boom'); },
			}), project()));
			await model.refresh();
			assert.deepStrictEqual({ status: model.status, needsYou: model.needsYou }, { status: CloudProjectsListStatus.Ready, needsYou: undefined });
		});

		test('a stopped state or a coordinator that has not started is reported and not polled', async () => {
			let reads = 0;
			const stopped = provider({ async getState() { return { stopped: true }; }, async listReceipts() { reads++; return { items: [receipt('1')] }; } });
			const model = store.add(new CloudProjectsOverviewModel(stopped, project()));
			await model.refresh();
			await model.poll();
			const pending = store.add(new CloudProjectsOverviewModel(provider({ async getState() { return { stopped: false, coordinatorStarted: false }; } }), project()));
			await pending.refresh();
			assert.deepStrictEqual({ reads, stopped: model.condition, pending: pending.condition }, { reads: 1, stopped: 'stopped', pending: 'coordinatorPending' });
		});

		test('failures map to states and retry recovers', async () => {
			let error: Error | undefined = new CloudProjectsApiError('denied', 'forbidden', 403, false);
			const model = store.add(new CloudProjectsOverviewModel(provider({
				async listReceipts() {
					if (error) {
						throw error;
					}
					return { items: [receipt('1')] };
				},
			}), project()));
			const statuses: CloudProjectsListStatus[] = [];
			for (const next of [error, new CloudProjectsApiError('gone', 'not_found', 404, false), new CloudProjectsApiError('sign in', 'not_signed_in', undefined, false), new Error('boom'), undefined]) {
				error = next;
				await model.refresh();
				statuses.push(model.status);
			}
			assert.deepStrictEqual(statuses, [CloudProjectsListStatus.NoAccess, CloudProjectsListStatus.NotFound, CloudProjectsListStatus.SignedOut, CloudProjectsListStatus.Error, CloudProjectsListStatus.Ready]);
		});

		test('a failed page keeps the loaded rows and can be retried', async () => {
			let fail = true;
			const model = store.add(new CloudProjectsOverviewModel(provider({
				async listReceipts(_projectId, options) {
					if (!options?.cursor) {
						return { items: [receipt('1')], nextCursor: 'a' };
					}
					if (fail) {
						throw new Error('boom');
					}
					return { items: [receipt('2')] };
				},
			}), project()));
			await model.refresh();
			await model.loadMore();
			assert.deepStrictEqual({ ids: model.items.map(item => item.id), failed: model.loadMoreFailed, hasMore: model.hasMore }, { ids: ['1'], failed: true, hasMore: true });
			fail = false;
			await model.loadMore();
			assert.deepStrictEqual({ ids: model.items.map(item => item.id), failed: model.loadMoreFailed }, { ids: ['1', '2'], failed: false });
		});

		test('a single library gateway miss is retried, and a repeated one is unavailable until retried', async () => {
			let misses = 1;
			let reads = 0;
			const miss = () => new CloudProjectsApiError('miss', 'upstream_gateway_miss', 404, false);
			const model = store.add(new CloudProjectsLibraryModel(provider({
				async listArtifacts() {
					reads++;
					if (misses-- > 0) {
						throw miss();
					}
					return { items: [{ tag: 't', name: 'n' }] };
				},
			}), project()));
			await model.refresh();
			const afterSingle = { status: model.status, reads };
			misses = 2;
			reads = 0;
			await model.refresh();
			const afterRepeated = { status: model.status, reads };
			misses = 0;
			await model.refresh();
			assert.deepStrictEqual([afterSingle, afterRepeated, model.status], [
				{ status: CloudProjectsListStatus.Ready, reads: 2 },
				{ status: CloudProjectsListStatus.Unavailable, reads: 2 },
				CloudProjectsListStatus.Ready,
			]);
		});

		test('a null artifact list is an empty library', async () => {
			const { client: overview } = client(() => new Response('{"artifacts":null}'));
			const model = store.add(new CloudProjectsLibraryModel(overview, project()));
			await model.refresh();
			assert.deepStrictEqual({ status: model.status, items: model.items.length }, { status: CloudProjectsListStatus.Ready, items: 0 });
		});
	});
});
