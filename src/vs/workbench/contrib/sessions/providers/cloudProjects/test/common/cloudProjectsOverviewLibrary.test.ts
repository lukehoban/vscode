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
import { CloudProjectAutomationsMock } from '../../common/cloudProjectsAutomationsMock.js';
import { CloudProjectOverviewMock } from '../../common/cloudProjectsOverviewMock.js';
import { CloudProjectsLibraryModel, CloudProjectsOverviewModel } from '../../common/cloudProjectsOverviewModel.js';
import {
	CLOUD_PROJECTS_MAX_ARTIFACT_BYTES,
	classifyCloudProjectArtifact,
	describeCloudProjectOutputSource,
	describeCloudProjectArtifactNotSaved,
	CloudProjectArtifactPresentation,
	createCloudProjectArtifactContent,
	getCloudProjectCountLines,
	ICloudProjectOutput,
	parseCloudProjectArtifactPage,
	parseCloudProjectCapacity,
	parseCloudProjectState,
	isSameArtifactVersion,
	parseCloudProjectDigest,
	parseCloudProjectOutput,
	parseCloudProjectOutputsPage,
} from '../../common/cloudProjectsOverviewTypes.js';
import { getCloudProjectOpenPullRequests } from '../../common/cloudProjectsNeedsAttention.js';
import { shouldOpenCloudProjectsTreeElement, shouldSwallowCloudProjectsBackdropPress } from '../../common/cloudProjectsModel.js';
import { CloudProjectsListStatus } from '../../common/cloudProjectsPagedModel.js';
import { cloudProjectsPaths } from '../../common/cloudProjectsPaths.js';

function project(overrides: Partial<ICloudProject> = {}): ICloudProject {
	return {
		projectId: 'project-1', name: 'Aster', createdAt: '2025-01-01T00:00:00Z', updatedAt: '2025-01-01T00:00:00Z',
		repositories: { mode: 'selected', repositories: [] }, coordinator: { sessionId: 'coordinator-1' }, ...overrides,
	};
}

function output(id: string, links: ICloudProjectOutput['links'] = []): ICloudProjectOutput {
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
				outputs: parseCloudProjectOutputsPage({ items: null }),
				artifacts: parseCloudProjectArtifactPage({ tag: 't', artifacts: null, reported: null, missing: null }),
				nothing: parseCloudProjectArtifactPage(null),
				mixed: parseCloudProjectOutputsPage({ items: [{ id: 'a', summary: 'One\u0000', url: 'javascript:alert(1)' }, 7, { id: 'b', kind: 'pullRequest', url: 'https://github.com/octo/r/pull/1' }], nextCursor: 'n', partial: true }),
			}, {
				outputs: { items: [], nextCursor: undefined, partial: false },
				artifacts: { items: [], nextCursor: undefined },
				nothing: { items: [], nextCursor: undefined },
				mixed: {
					items: [
						{ id: 'a', kind: 'unknown', action: undefined, text: 'One', createdAt: undefined, sessionId: undefined, repositoryId: undefined, repository: undefined, artifact: undefined, automation: undefined, links: [] },
						{ id: 'b', kind: 'pullRequest', action: undefined, text: 'Pull request #1', createdAt: undefined, sessionId: undefined, repositoryId: undefined, repository: 'octo/r', artifact: undefined, automation: undefined, links: [{ kind: 'pullRequest', url: 'https://github.com/octo/r/pull/1', title: undefined, number: 1, repository: 'octo/r' }] },
					],
					nextCursor: 'n',
					partial: true,
				},
			});
		});

		test('an artifacts page takes its tag from the top level, lists reported and missing files, and pages on cursor', () => {
			const page = parseCloudProjectArtifactPage({
				tag: 'run-1', cursor: 'next',
				artifacts: [{ name: 'a.md', sourceSessionId: 's1', size: 3, etag: '"e1"', createdAt: 'c', updatedAt: 'u' }, { size: 1 }],
				reported: [{ tag: 'other', name: 'r.txt', size: 2, etag: 'e2', updatedAt: 'u', reportedAt: 'r' }, { name: 'no-tag' }],
				missing: [{ name: 'big.bin', path: '/x/big.bin', size: 9, maxBytes: 5, reason: 'too_large' }],
			});
			assert.deepStrictEqual({
				items: page.items.map(item => [item.state, item.tag, item.name, item.etag, item.sessionId, item.reason]),
				nextCursor: page.nextCursor,
				nextCursorAlias: parseCloudProjectArtifactPage({ tag: 't', nextCursor: 'n2' }).nextCursor,
			}, {
				items: [
					['saved', 'run-1', 'a.md', '"e1"', 's1', undefined],
					['reported', 'other', 'r.txt', 'e2', undefined, undefined],
					['missing', 'run-1', 'big.bin', undefined, undefined, 'too_large'],
				],
				nextCursor: 'next',
				nextCursorAlias: 'n2',
			});
		});

		test('tag, name and etag keep their raw values, however long or odd', () => {
			const name = `${'a'.repeat(600)}\n é/ü.md`;
			const [item] = parseCloudProjectArtifactPage({ tag: 't'.repeat(700), artifacts: [{ name, etag: 'e'.repeat(600) }] }).items;
			assert.deepStrictEqual([item.tag.length, item.name === name, item.etag?.length], [700, true, 600]);
		});

		test('state and capacity follow the service shapes and take atCapacity as given', () => {
			const state = parseCloudProjectState({ version: 3, inProgress: 2, inProgressComplete: true, repositories: [{ repositoryId: 7, inProgress: 1, workers: { live: 1, settingUp: 0, working: 1, needsAnswer: 0, unverified: 0, complete: true } }], workers: { live: 2 }, needsYou: { cap: 5, count: 1, deferred: 0 }, dailyWorkerCap: 10, usage: { day: 3, allocations: 1, remaining: 7 }, concurrentWorkers: { limit: 3, source: 'plan', running: 3, complete: true, atCapacity: false } });
			const capacity = parseCloudProjectCapacity({
				ownerConcurrency: { limit: null, inUse: 5 }, ownerWait: { gate: 'github_quota', resetAt: '2025-01-01T00:00:00Z' },
				concurrentWorkers: { running: 3, limit: 3 }, totals: { queued: 1, waiting: 2, blocked: 0, stalled: 4, held: 5, complete: false },
				repositories: [{ quota: { limiting: true, resetAt: 'r', remaining: 9, limit: 10 }, backlog: { queued: 1, more: true, items: [{ state: 'waiting', reason: 'concurrency_cap' }, 5] } }, null], repositoriesComplete: false,
			});
			assert.deepStrictEqual({ state, capacity, none: parseCloudProjectCapacity(null).concurrentWorkers.atCapacity }, {
				state: { version: '3', inProgress: 2, inProgressComplete: true, repositories: [{ repositoryId: '7', inProgress: 1, workers: { live: 1, settingUp: 0, working: 1, needsAnswer: 0, unverified: 0, complete: true } }], workers: { live: 2, settingUp: undefined, working: undefined, needsAnswer: undefined, unverified: undefined, complete: undefined }, needsYou: { cap: 5, count: 1, deferred: 0 }, dailyWorkerCap: 10, usage: { day: 3, allocations: 1, remaining: 7 }, concurrentWorkers: { limit: 3, source: 'plan', running: 3, complete: true, atCapacity: false } },
				capacity: {
					ownerConcurrency: { limit: undefined, inUse: 5 }, ownerWait: { gate: 'github_quota', resetAt: '2025-01-01T00:00:00Z' },
					concurrentWorkers: { limit: 3, source: undefined, running: 3, complete: undefined, atCapacity: false },
					totals: { queued: 1, waiting: 2, blocked: 0, stalled: 4, held: 5, complete: false },
					repositories: [{ quotaLimiting: true, quotaResetAt: 'r', quotaRemaining: 9, quotaLimit: 10, backlog: { queued: 1, waiting: undefined, blocked: undefined, more: true, complete: undefined }, backlogReasons: ['concurrency_cap'] }],
					repositoriesComplete: false,
				},
				none: false,
			});
		});

		test('output rows read the service field names, build a label without a title, and keep rows without an id', () => {
			const page = parseCloudProjectOutputsPage({
				items: [
					{ id: 'o1', reportedAt: '2025-01-01T00:00:00Z', reportedBySessionId: 's1', kind: 'pullRequest', action: 'opened', url: 'https://github.com/o/r/pull/18' },
					{ id: 'o2', createdAt: 'old', reportedBySessionId: 's2', kind: 'issue', title: 'Titled' },
					{ reportedAt: 't', kind: 'pullRequest', action: 'merged', url: 'https://github.com/o/r/pull/19' },
				]
			});
			assert.deepStrictEqual(page.items.map(item => [item.id, item.text, item.createdAt, item.sessionId]), [
				['o1', 'Pull request #18 opened', '2025-01-01T00:00:00Z', 's1'],
				['o2', 'Titled', 'old', 's2'],
				['https://github.com/o/r/pull/19@t', 'Pull request #19 merged', 't', undefined],
			]);
		});

		test('live output fields: the repository comes from its id, the number from the address, and files and automations label untitled rows', async () => {
			const records = [
				{ outputId: 'o1', kind: 'pullRequest', action: 'opened', url: 'https://github.com/octo/aster-editor/pull/42', repositoryId: 7, verification: { state: 'ok' } },
				{ outputId: 'o2', kind: 'artifact', artifact: { tag: 't', name: 'report.md' }, repositoryId: '8' },
				{ outputId: 'o3', kind: 'automationRun', automation: { automationId: 'a1', name: 'Weekly review' }, repositoryId: '9' },
				{ outputId: 'o4', kind: 'artifact', artifact: {}, automation: 'x' },
			];
			const model = store.add(new CloudProjectsOverviewModel(provider({ async listOutputs() { return parseCloudProjectOutputsPage({ items: records }); } }), project({ repositories: { mode: 'selected', repositories: [{ repositoryId: '7', fullName: 'octo/aster-editor' }, { repositoryId: '8', fullName: 'octo/docs' }] } })));
			await model.refresh();
			assert.deepStrictEqual(model.items.map(item => [item.text, item.repository, describeCloudProjectOutputSource(item), item.links[0]?.number]), [
				['Pull request #42 opened', 'octo/aster-editor', 'octo/aster-editor#42', 42],
				['File report.md', 'octo/docs', 'octo/docs', undefined],
				['Automation Weekly review', undefined, undefined, undefined],
				['Automation x', undefined, undefined, undefined],
			]);
		});

		test('a reported artifact names its reporting session, and a missing date stays empty', () => {
			const [reported, saved] = [...parseCloudProjectArtifactPage({ tag: 't', artifacts: [{ name: 'b.md' }], reported: [{ tag: 't', name: 'a.md', reportedBySessionId: 's9', reportedAt: '2025-01-01T00:00:00Z' }] }).items].sort((a, b) => a.name.localeCompare(b.name));
			assert.deepStrictEqual([reported.sessionId, reported.createdAt, saved.sessionId, saved.createdAt], ['s9', '2025-01-01T00:00:00Z', undefined, undefined]);
		});

		test('the mock uses the live field names', async () => {
			const mock = new CloudProjectOverviewMock(() => Date.parse('2030-01-01T00:00:00Z'));
			const { items } = await mock.listOutputs('p');
			const files = await mock.listArtifacts('p');
			assert.deepStrictEqual({ repositories: items.map(item => item.repositoryId), reporters: files.items.map(file => file.sessionId) }, { repositories: ['981234', '981234', '981234', '981235', '981234', '981234', '981235'], reporters: ['session-review', undefined, undefined, undefined] });
		});

		test('the sample counts cover the outputs the sample lists', async () => {
			const mock = new CloudProjectOverviewMock();
			const [{ items }, counts] = await Promise.all([mock.listOutputs('p'), mock.getOutputCounts()]);
			assert.deepStrictEqual({ total: counts.total, lines: getCloudProjectCountLines(counts).length }, { total: items.length, lines: new Set(items.map(item => `${item.kind} ${item.action}`)).size });
		});

		test('the digest fingerprint ignores the window and observation time', () => {
			const a = parseCloudProjectDigest({ since: '1', until: '2', observedAt: 'x', changes: { a: 1 } });
			const b = parseCloudProjectDigest({ since: '3', until: '4', observedAt: 'y', changes: { a: 1 } });
			assert.deepStrictEqual([a.fingerprint === b.fingerprint, a.fingerprint === parseCloudProjectDigest({ since: '3', changes: { a: 2 } }).fingerprint], [true, false]);
		});

		test('a file that was not saved is explained in a sentence, never by its reason code', () => {
			assert.deepStrictEqual([
				describeCloudProjectArtifactNotSaved('too_large', '8.0 MB'),
				describeCloudProjectArtifactNotSaved('tooLarge'),
				describeCloudProjectArtifactNotSaved('something_new', '8.0 MB'),
				describeCloudProjectArtifactNotSaved(undefined),
			], ['Not saved because it is larger than 8.0 MB.', 'Not saved because it is too large.', 'Not saved.', 'Not saved.']);
		});

		test('a double-click does not open a section twice, but still opens other rows', () => {
			assert.deepStrictEqual([
				shouldOpenCloudProjectsTreeElement('section', 'click'),
				shouldOpenCloudProjectsTreeElement('section', 'dblclick'),
				shouldOpenCloudProjectsTreeElement('inbox', 'dblclick'),
				shouldOpenCloudProjectsTreeElement('project', 'dblclick'),
				shouldOpenCloudProjectsTreeElement('section', undefined),
			], [true, false, false, true, true]);
		});

		test('an open pull request row carries its title, number and repository from the address', () => {
			const outputs = [parseCloudProjectOutput({ id: 'o1', kind: 'pullRequest', action: 'opened', title: 'Improve navigation', url: 'https://github.com/octo/aster/pull/42', reportedAt: '2025-01-18T10:00:00Z' }), parseCloudProjectOutput({ id: 'o2', kind: 'pullRequest', url: 'https://github.com/octo/aster/pull/43' })].filter((o): o is NonNullable<typeof o> => !!o);
			assert.deepStrictEqual(getCloudProjectOpenPullRequests(outputs).map(({ label, title, repository, number }) => ({ label, title, repository, number })), [
				{ label: 'Improve navigation', title: 'Improve navigation', repository: 'octo/aster', number: 42 },
				{ label: 'Pull request #43', title: undefined, repository: 'octo/aster', number: 43 },
			]);
		});

		test('a press on the modal backdrop right after a section opened is swallowed, later or elsewhere it is not', () => {
			assert.deepStrictEqual([
				shouldSwallowCloudProjectsBackdropPress(true, 150),
				shouldSwallowCloudProjectsBackdropPress(true, 5000),
				shouldSwallowCloudProjectsBackdropPress(false, 150),
			], [true, false, false]);
		});

		test('versions compare by etag ignoring quotes and weak markers', () => {
			assert.deepStrictEqual([isSameArtifactVersion('"a"', 'W/"a"'), isSameArtifactVersion('a', 'b'), isSameArtifactVersion(undefined, 'b')], [true, false, true]);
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
			const presentations = await Promise.all(items.filter(item => item.state !== 'missing').map(async item => (await mock.downloadArtifact(item)).presentation));
			assert.deepStrictEqual(presentations, [CloudProjectArtifactPresentation.Markdown, CloudProjectArtifactPresentation.HtmlSource, CloudProjectArtifactPresentation.Download]);
		});
	});

	suite('client', () => {

		test('requests use the service routes', async () => {
			const { client: overview, requests } = client(url => url.startsWith('artifacts') ? new Response('hi', { headers: { 'Content-Type': 'text/plain' } }) : new Response('{}'));
			await overview.getState('p/1');
			await overview.getCapacity('p');
			await overview.getDigest('p', '2025-01-01T00:00:00Z');
			await overview.listOutputs('p', { limit: 100, cursor: 'c' });
			await overview.markLooked('p');
			await overview.downloadArtifact({ tag: 'a b', name: 'n.txt', etag: 'e' });
			const odd = `${'x'.repeat(600)}/ü?&.md`;
			await overview.downloadArtifact({ tag: 't', name: odd });
			assert.deepStrictEqual({
				requests: requests.map(request => `${request.method} ${request.url}${request.body ? ` ${request.body}` : ''}`),
				counts: cloudProjectsPaths.projectOutputs('p', { order: 'newest', limit: 1, bucket: 'hour', since: 's', until: 'u' }),
			}, {
				requests: [
					'GET projects/p%2F1/state',
					'GET projects/p/capacity',
					'GET projects/p/digest?since=2025-01-01T00%3A00%3A00Z',
					'GET projects/p/outputs?order=newest&limit=100&cursor=c',
					'PUT projects/p/looked {}',
					'GET artifacts?tag=a%20b&name=n.txt&etag=e',
					`GET artifacts?tag=t&name=${encodeURIComponent(odd)}`,
				],
				counts: 'projects/p/outputs?order=newest&limit=1&bucket=hour&since=s&until=u',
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

		test('a download whose etag differs from the listing is refused, and an empty answer to a range read is an empty file', async () => {
			const { client: changed } = client(() => new Response('x', { headers: { ETag: '"new"' } }));
			await assert.rejects(() => changed.downloadArtifact({ tag: 't', name: 'n', etag: '"old"' }), (error: CloudProjectsApiError) => error.code === 'artifact_changed');
			const { client: empty } = client(() => new Response(null, { status: 416 }));
			assert.strictEqual((await empty.downloadArtifact({ tag: 't', name: 'n.txt' })).bytes.byteLength, 0);
			const { client: other } = client(() => new Response(null, { status: 416, headers: { 'Content-Range': 'bytes */5' } }));
			await assert.rejects(() => other.downloadArtifact({ tag: 't', name: 'n.txt' }));
		});

		test('a declared size over the cap is refused before reading', async () => {
			const { client: overview } = client(() => new Response('x', { headers: { 'Content-Length': String(CLOUD_PROJECTS_MAX_ARTIFACT_BYTES + 1) } }));
			await assert.rejects(() => overview.downloadArtifact({ tag: 't', name: 'n' }), (error: CloudProjectsApiError) => error.code === 'content_too_large');
		});
	});

	suite('models', () => {

		test('receipts page on nextCursor and not on the number of rows', async () => {
			const requests: (string | undefined)[] = [];
			const pages: Record<string, { items: ICloudProjectOutput[]; nextCursor?: string; partial: boolean }> = {
				'': { items: [], nextCursor: 'a', partial: false },
				'a': { items: [output('1'), output('2')], nextCursor: 'b', partial: false },
				'b': { items: [output('2'), output('3')], partial: false },
			};
			const model = store.add(new CloudProjectsOverviewModel(provider({
				async listOutputs(_projectId, options) {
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

		test('state, needs-you count and linked items come from the service', async () => {
			const model = store.add(new CloudProjectsOverviewModel(provider({
				async getState() { return { repositories: [], workers: {}, concurrentWorkers: { atCapacity: true } }; },
				async getNeedsYouCount() { return 3; },
				async listOutputs() { return { items: [output('1', [{ kind: 'pullRequest', url: 'https://github.com/o/r/pull/1' }])], partial: false }; },
			}), project()));
			await model.refresh();
			assert.deepStrictEqual({ atCapacity: model.state?.concurrentWorkers.atCapacity, needsYou: model.needsYou, links: model.linkedItems.map(link => link.url) }, {
				atCapacity: true, needsYou: 3, links: ['https://github.com/o/r/pull/1'],
			});
		});

		test('a poll with nothing new does not fire a change', async () => {
			const model = store.add(new CloudProjectsOverviewModel(provider({}), project()));
			await model.refresh();
			let changes = 0;
			store.add(model.onDidChange(() => changes++));
			await model.poll();
			assert.strictEqual(changes, 0);
		});

		test('the overview is marked as looked at only when the user opened it, once it was read', async () => {
			const looked: string[] = [];
			const model = store.add(new CloudProjectsOverviewModel(provider({ async markLooked(projectId) { looked.push(projectId); } }), project()));
			await model.refresh();
			const restored = [...looked];
			model.look();
			const selected = [...looked];
			const opened = store.add(new CloudProjectsOverviewModel(provider({ async markLooked(projectId) { looked.push(projectId); } }), project()));
			opened.look();
			const beforeRead = looked.length;
			await opened.refresh();
			assert.deepStrictEqual({ restored, selected, beforeRead, afterRead: looked.length }, { restored: [], selected: ['project-1'], beforeRead: 1, afterRead: 2 });
		});

		test('looking is sent once per open, even when the list is refreshed or retried, and a failure is silent', async () => {
			let looked = 0;
			const model = store.add(new CloudProjectsOverviewModel(provider({ async markLooked() { looked++; throw new Error('boom'); } }), project()));
			model.look();
			await model.refresh();
			model.look();
			await model.refresh();
			await model.retryAutomations();
			assert.deepStrictEqual({ looked, status: model.status }, { looked: 1, status: CloudProjectsListStatus.Ready });
		});

		test('retrying the automations reads only them', async () => {
			let fail = true;
			let outputReads = 0;
			const automations = Object.assign(new CloudProjectAutomationsMock(), { listAutomations: (ids: readonly string[]) => fail ? Promise.reject(new Error('no')) : new CloudProjectAutomationsMock().listAutomations(ids) });
			const model = store.add(new CloudProjectsOverviewModel(provider({ async listOutputs() { outputReads++; return { items: [], partial: false }; } }), project(), automations));
			await model.refresh();
			const failed = model.automationsFailed;
			fail = false;
			await model.retryAutomations();
			assert.deepStrictEqual({ failed, now: model.automationsFailed, loaded: model.automations !== undefined, outputReads }, { failed: true, now: false, loaded: true, outputReads: 1 });
		});

		test('a failing summary does not fail the list', async () => {
			const model = store.add(new CloudProjectsOverviewModel(provider({
				async getState() { throw new Error('boom'); },
				async getNeedsYouCount() { throw new Error('boom'); },
			}), project()));
			await model.refresh();
			assert.deepStrictEqual({ status: model.status, needsYou: model.needsYou }, { status: CloudProjectsListStatus.Ready, needsYou: undefined });
		});

		test('stopped and pending projects are reported from the project and not polled', async () => {
			let reads = 0;
			const counting = provider({ async listOutputs() { reads++; return { items: [output('1')], partial: false }; } });
			const stopped = store.add(new CloudProjectsOverviewModel(counting, project({ status: 'stopped' })));
			await stopped.refresh();
			await stopped.poll();
			const pending = store.add(new CloudProjectsOverviewModel(counting, project({ coordinator: null })));
			assert.deepStrictEqual({ reads, stopped: stopped.condition, pending: pending.condition }, { reads: 1, stopped: 'stopped', pending: 'coordinatorPending' });
		});

		test('state, capacity and needs-you refresh when the digest is unchanged or its read fails, and a failed list read keeps the old digest', async () => {
			let version = 1;
			let digestFails = false;
			let fingerprint = 'same';
			let listFails = false;
			let reads = 0;
			const model = store.add(new CloudProjectsOverviewModel(provider({
				async getDigest() { if (digestFails) { throw new Error('no'); } return { fingerprint }; },
				async getState() { return { repositories: [], workers: { live: version }, concurrentWorkers: { atCapacity: false } }; },
				async getNeedsYouCount() { return version; },
				async listOutputs() { reads++; if (listFails) { throw new Error('no'); } return { items: [output(`${version}`)], partial: false }; },
			}), project()));
			await model.refresh();
			version = 2;
			await model.poll();
			const unchanged = [reads, model.state?.workers.live, model.needsYou];
			version = 3;
			digestFails = true;
			await model.poll();
			const failedDigest = [model.state?.workers.live, model.needsYou];
			digestFails = false;
			fingerprint = 'changed';
			listFails = true;
			await model.poll();
			const before = reads;
			listFails = false;
			await model.poll();
			assert.deepStrictEqual({ unchanged, failedDigest, rereadAfterFailure: reads > before }, { unchanged: [1, 2, 2], failedDigest: [3, 3], rereadAfterFailure: true });
		});

		test('an unchanged digest means the list is not read again, and a changed one reads it', async () => {
			let fingerprint = 'a';
			let reads = 0;
			const model = store.add(new CloudProjectsOverviewModel(provider({
				async getDigest() { return { fingerprint }; },
				async listOutputs() { reads++; return { items: [output('1')], partial: false }; },
			}), project()));
			await model.refresh();
			await model.poll();
			const afterFirst = reads;
			await model.poll();
			const afterUnchanged = reads;
			fingerprint = 'b';
			await model.poll();
			assert.deepStrictEqual([afterFirst, afterUnchanged, reads], [1, 1, 2]);
		});

		test('failures map to states and retry recovers', async () => {
			let error: Error | undefined = new CloudProjectsApiError('denied', 'forbidden', 403, false);
			const model = store.add(new CloudProjectsOverviewModel(provider({
				async listOutputs() {
					if (error) {
						throw error;
					}
					return { items: [output('1')], partial: false };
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
				async listOutputs(_projectId, options) {
					if (!options?.cursor) {
						return { items: [output('1')], nextCursor: 'a', partial: false };
					}
					if (fail) {
						throw new Error('boom');
					}
					return { items: [output('2')], partial: false };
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
					return { items: [{ tag: 't', name: 'n', state: 'saved' as const }] };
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
