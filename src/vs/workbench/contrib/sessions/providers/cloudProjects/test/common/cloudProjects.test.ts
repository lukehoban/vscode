/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { encodeBase64, encodeHex, VSBuffer } from '../../../../../../../base/common/buffer.js';
import { runWithFakedTimers } from '../../../../../../../base/test/common/timeTravelScheduler.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import {
	CloudProjectsMockProvider,
	filterVisibleCloudProjects,
	type ICloudProject,
	parseCloudProject,
	parseCloudProjectsIndex,
	parseCloudProjectMessage,
	parseCloudProjectSession,
	restoreShortenedCloudProjectMessage,
	selectCloudProjectsProvider,
} from '../../common/cloudProjects.js';
import { CloudProjectsApiClient, type CloudProjectsFetch } from '../../common/cloudProjectsApi.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';

suite('Cloud Projects foundation', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('tolerates optional project fields and numeric repository identifiers', () => {
		const project = parseCloudProject({
			projectId: 'project-a',
			name: 'A project',
			createdAt: '2025-01-01T00:00:00Z',
			updatedAt: '2025-01-02T00:00:00Z',
			repositories: {
				mode: 'selected',
				repositories: [
					{ repositoryId: 123, fullName: 'octo/example' },
					{ repositoryId: null, fullName: 'octo/ignored' },
					{ repositoryId: '456', fullName: 7 },
				],
				truncated: true,
			},
			coordinator: { sessionId: 'session-a', hold: { resetAt: 'later', extraField: true } },
			unexpectedField: { arbitrary: true },
		});
		if (!project) {
			throw new Error('The valid project should parse.');
		}
		assert.deepStrictEqual(project, {
			projectId: 'project-a',
			name: 'A project',
			createdAt: '2025-01-01T00:00:00Z',
			updatedAt: '2025-01-02T00:00:00Z',
			color: undefined,
			icon: undefined,
			orchestrator: undefined,
			status: undefined,
			repositories: {
				mode: 'selected',
				repositories: [{ repositoryId: '123', fullName: 'octo/example' }],
				truncated: true,
			},
			coordinator: { sessionId: 'session-a', hold: { resetAt: 'later' } },
		});
		assert.deepStrictEqual(parseCloudProjectsIndex({
			projects: [
				project,
				{ ...project, orchestrator: true },
				{ projectId: 'incomplete' },
			],
			writable: false,
		}), { projects: [project], writable: false });
	});

	test('keeps a valid conversation when individual tool and part fields are malformed', () => {
		const message = parseCloudProjectMessage({
			id: 'message-a',
			role: 'assistant',
			text: 'The review is complete.',
			tools: [{ id: 'tool-a', name: 'review', status: 'completed' }, { id: 2, name: 'ignored', status: 'failed' }],
			parts: [{ kind: 'text', text: 'The review is complete.' }, { kind: 2 }],
			images: [{ contentType: 'image/png', data: 'data' }, null],
			unsupportedField: Symbol('ignored'),
		});
		assert.deepStrictEqual(message, {
			id: 'message-a',
			role: 'assistant',
			text: 'The review is complete.',
			turnId: undefined,
			source: undefined,
			createdAt: undefined,
			streaming: undefined,
			quiet: undefined,
			tools: [{ id: 'tool-a', name: 'review', status: 'completed', input: undefined, output: undefined, error: undefined, progressMessage: undefined }],
			parts: [{ kind: 'text', text: 'The review is complete.', toolId: undefined }],
			images: [{ contentType: 'image/png', data: 'data', expired: undefined }],
			content: undefined,
		});
		assert.deepStrictEqual(parseCloudProjectSession({
			session: { sessionId: 'session-a', title: 'Review', status: 'waiting', activeTurnId: 'turn-a' },
			messages: [{ id: 'message-a', role: 'assistant', text: 'safe' }, { id: 'broken' }],
		})?.messages.map(item => item.id), ['message-a']);
	});

	test('reads the parent session wherever the response puts it', () => {
		const parentOf = (value: unknown) => parseCloudProjectSession(value)?.parentSessionId;
		assert.deepStrictEqual([
			parentOf({ session: { sessionId: 'a', parentSessionId: 'p1' }, messages: [] }),
			parentOf({ session: { sessionId: 'a', navigation: { parentSessionId: 'p2' } }, messages: [] }),
			parentOf({ session: { sessionId: 'a' }, parentSessionId: 'p3', messages: [] }),
			parentOf({ session: { sessionId: 'a' }, navigation: { parentSessionId: 'p4' }, messages: [] }),
			parentOf({ session: { sessionId: 'a' }, messages: [] }),
		], ['p1', 'p2', 'p3', 'p4', undefined]);
	});

	test('restores shortened messages from every verified history slice', async () => {
		const message = { id: 'long-message', role: 'assistant', text: 'All slices were read.' };
		const bytes = VSBuffer.fromString(JSON.stringify(message));
		const splitAt = Math.floor(bytes.byteLength / 2);
		const first = VSBuffer.wrap(bytes.buffer.subarray(0, splitAt));
		const second = VSBuffer.wrap(bytes.buffer.subarray(splitAt));
		const digestInput = new Uint8Array(bytes.byteLength);
		digestInput.set(bytes.buffer);
		const digest = encodeHex(VSBuffer.wrap(new Uint8Array(await crypto.subtle.digest('SHA-256', digestInput))));
		const requestedCursors: string[] = [];

		assert.deepStrictEqual(await restoreShortenedCloudProjectMessage(
			{ cursor: 'slice-one', bytes: bytes.byteLength, digest: `sha256:${digest}` },
			async cursor => {
				requestedCursors.push(cursor);
				return cursor === 'slice-one'
					? { cursor, data: encodeBase64(first), nextCursor: 'slice-two' }
					: { cursor, data: encodeBase64(second) };
			},
		), {
			id: 'long-message',
			role: 'assistant',
			text: 'All slices were read.',
			turnId: undefined,
			source: undefined,
			createdAt: undefined,
			streaming: undefined,
			quiet: undefined,
			tools: [],
			parts: [],
			images: [],
			content: undefined,
		});
		assert.deepStrictEqual(requestedCursors, ['slice-one', 'slice-two']);
		await assert.rejects(restoreShortenedCloudProjectMessage(
			{ cursor: 'slice-one', bytes: bytes.byteLength + 1, digest },
			async cursor => ({ cursor, data: encodeBase64(bytes) }),
		), /length did not match/);
		await assert.rejects(restoreShortenedCloudProjectMessage(
			{ cursor: 'slice-one', bytes: bytes.byteLength, digest: '0'.repeat(64) },
			async cursor => ({ cursor, data: encodeBase64(bytes) }),
		), /digest did not match/);
	});

	test('hides orchestrator projects from mock listings and stays inactive while disabled', async () => {
		const mockProvider = new CloudProjectsMockProvider();
		const projects = await mockProvider.listProjects();
		assert.deepStrictEqual(projects.map(project => project.projectId), ['project-aster']);
		assert.deepStrictEqual(filterVisibleCloudProjects([
			{ ...projects[0], orchestrator: true },
			projects[0],
		]).map(project => project.projectId), ['project-aster']);
		assert.strictEqual(selectCloudProjectsProvider(false, true, mockProvider, mockProvider), undefined);
		assert.strictEqual(selectCloudProjectsProvider(true, true, mockProvider, mockProvider), mockProvider);
	});

	test('falls back to sample data only when the service is unreachable', async () => {
		class UnavailableProvider extends CloudProjectsMockProvider {
			override async listProjects(): Promise<readonly ICloudProject[]> {
				throw new TypeError('network unavailable');
			}
		}
		const mockProvider = new CloudProjectsMockProvider();
		const selectedProvider = selectCloudProjectsProvider(true, false, new UnavailableProvider(), mockProvider);
		assert.deepStrictEqual(await selectedProvider?.listProjects(), await mockProvider.listProjects());

		class UnauthorizedProvider extends CloudProjectsMockProvider {
			override async listProjects(): Promise<readonly ICloudProject[]> {
				throw new CloudProjectsApiError('Not authorized.', 'not_authorized', 403, false);
			}
		}
		const unauthorizedProvider = selectCloudProjectsProvider(true, false, new UnauthorizedProvider(), mockProvider);
		if (!unauthorizedProvider) {
			throw new Error('Enabled Cloud Projects must select a provider.');
		}
		await assert.rejects(unauthorizedProvider.listProjects(), /Not authorized/u);
	});

	test('retries an unknown write outcome with the exact same identifier and body', async () => {
		const requests: { body: BodyInit | null | undefined; authorization: string | null }[] = [];
		let attempt = 0;
		const fetcher: CloudProjectsFetch = async (_input, init) => {
			requests.push({
				body: init?.body,
				authorization: new Headers(init?.headers).get('Authorization'),
			});
			if (attempt++ === 0) {
				throw new TypeError('network failed');
			}
			return new Response(JSON.stringify({ status: 'accepted' }), { status: 200 });
		};
		const client = new CloudProjectsApiClient(async () => 'test-token', fetcher);
		await client.write('/sessions/session-a/commands', { commandId: 'same-id', kind: 'message', payload: { text: 'hello' } });

		assert.deepStrictEqual(requests, [
			{ body: '{"commandId":"same-id","kind":"message","payload":{"text":"hello"}}', authorization: 'Bearer test-token' },
			{ body: '{"commandId":"same-id","kind":"message","payload":{"text":"hello"}}', authorization: 'Bearer test-token' },
		]);
	});

	test('retries server errors with requestId and preserves conditional-write headers', async () => {
		const requests: { body: BodyInit | null | undefined; method: string | undefined; ifMatch: string | null; authorization: string | null }[] = [];
		let attempt = 0;
		const fetcher: CloudProjectsFetch = async (_input, init) => {
			requests.push({
				body: init?.body,
				method: init?.method,
				ifMatch: new Headers(init?.headers).get('If-Match'),
				authorization: new Headers(init?.headers).get('Authorization'),
			});
			return attempt++ === 0
				? new Response(JSON.stringify({ error: { code: 'temporarily_unavailable', message: 'Try again.' } }), { status: 503 })
				: new Response(JSON.stringify({ status: 'accepted' }), { status: 200 });
		};
		const client = new CloudProjectsApiClient(async () => 'test-token', fetcher);
		await client.write('/projects/project-a/repositories/repository-a', { requestId: 'same-request', fullName: 'octo/repo' }, {
			idField: 'requestId',
			method: 'PUT',
			headers: { 'If-Match': '"revision-a"', Authorization: 'must-not-override-session' },
		});

		assert.deepStrictEqual(requests, [
			{ body: '{"requestId":"same-request","fullName":"octo/repo"}', method: 'PUT', ifMatch: '"revision-a"', authorization: 'Bearer test-token' },
			{ body: '{"requestId":"same-request","fullName":"octo/repo"}', method: 'PUT', ifMatch: '"revision-a"', authorization: 'Bearer test-token' },
		]);
	});

	suite('shared transport', () => {
		function json(status: number, body: unknown, headers: Record<string, string> = {}): Response {
			return new Response(JSON.stringify(body), { status, headers });
		}

		test('resends an unknown outcome twice at most, waiting at least 400 ms or the Retry-After header', () => runWithFakedTimers({ useFakeTimers: true }, async () => {
			const times: number[] = [];
			const bodies: unknown[] = [];
			const start = Date.now();
			const fetcher: CloudProjectsFetch = async (_input, init) => {
				times.push(Date.now() - start);
				bodies.push(init?.body);
				return times.length === 1 ? json(503, { error: { code: 'busy', message: 'x' } }, { 'Retry-After': '2' }) : new Response('not json', { status: 200 });
			};
			const client = new CloudProjectsApiClient(async () => 't', fetcher);
			const error = await client.write('/x', { commandId: 'c' }).catch(e => e as CloudProjectsApiError);
			assert.deepStrictEqual({ times, same: new Set(bodies).size, code: (error as CloudProjectsApiError).code }, { times: [0, 2000, 2400], same: 1, code: 'invalid_response' });
		}));

		test('does not wait past ten seconds in total and never resends other 4xx', () => runWithFakedTimers({ useFakeTimers: true }, async () => {
			let calls = 0;
			const slow = new CloudProjectsApiClient(async () => 't', async () => { calls++; return json(503, { error: { code: 'busy', message: 'x' } }, { 'Retry-After': '30' }); });
			await slow.write('/x', { commandId: 'c' }).catch(() => undefined);
			const slowCalls = calls;
			calls = 0;
			const refused = new CloudProjectsApiClient(async () => 't', async () => { calls++; return json(409, { error: { code: 'command_conflict', message: 'x' } }); });
			await refused.write('/x', { commandId: 'c' }).catch(() => undefined);
			assert.deepStrictEqual({ slowCalls, refusedCalls: calls }, { slowCalls: 1, refusedCalls: 1 });
		}));

		test('a 404 without an error body is retried at once, twice; one with a body is not', () => runWithFakedTimers({ useFakeTimers: true }, async () => {
			const times: number[] = [];
			const start = Date.now();
			const client = new CloudProjectsApiClient(async () => 't', async () => { times.push(Date.now() - start); return new Response('', { status: 404 }); });
			const writeError = await client.write('/x', { commandId: 'c' }).catch(e => e as CloudProjectsApiError);
			const readTimes: number[] = [];
			const reader = new CloudProjectsApiClient(async () => 't', async () => { readTimes.push(Date.now() - start); return new Response('', { status: 404 }); });
			const readError = await reader.get('/x').catch(e => e as CloudProjectsApiError);
			let withBody = 0;
			const real = new CloudProjectsApiClient(async () => 't', async () => { withBody++; return json(404, { error: { code: 'not_found', message: 'x' } }); });
			await real.get('/x').catch(() => undefined);
			assert.deepStrictEqual({ times, writeCode: (writeError as CloudProjectsApiError).code, readCalls: readTimes.length, readCode: (readError as CloudProjectsApiError).code, withBody }, { times: [0, 0, 0], writeCode: 'gateway_miss', readCalls: 3, readCode: 'gateway_miss', withBody: 1 });
		}));

		test('a write with retries 0 is sent exactly once, even on a gateway miss or server failure', () => runWithFakedTimers({ useFakeTimers: true }, async () => {
			const calls: string[] = [];
			const miss = new CloudProjectsApiClient(async () => 't', async () => { calls.push('miss'); return new Response('', { status: 404 }); });
			const missError = await miss.write('/x', { commandId: 'c' }, { retries: 0 }).catch(e => e as CloudProjectsApiError);
			const failing = new CloudProjectsApiClient(async () => 't', async () => { calls.push('5xx'); return json(503, { error: { code: 'busy', message: 'x' } }); });
			const failError = await failing.write('/x', { commandId: 'c' }, { retries: 0 }).catch(e => e as CloudProjectsApiError);
			assert.deepStrictEqual({ calls, codes: [(missError as CloudProjectsApiError).code, (failError as CloudProjectsApiError).code] }, { calls: ['miss', '5xx'], codes: ['gateway_miss', 'busy'] });
		}));

		test('person_token_required has its own message and is not retried', async () => {
			let calls = 0;
			const client = new CloudProjectsApiClient(async () => 't', async () => { calls++; return json(403, { error: { code: 'person_token_required', message: 'x' } }); });
			const error = await client.get('/x').catch(e => e as CloudProjectsApiError);
			assert.deepStrictEqual({ calls, code: (error as CloudProjectsApiError).code, message: (error as CloudProjectsApiError).message }, { calls: 1, code: 'person_token_required', message: 'This can\'t be done from VS Code yet. Use the web.' });
		});
	});

	test('treats inbox delivery failures and explicit rejected receipts as definite refusals', async () => {
		let attempts = 0;
		const refusedFetch: CloudProjectsFetch = async () => {
			attempts++;
			return new Response(JSON.stringify({ error: { code: 'inbox_delivery_failed', message: 'Not delivered.' } }), { status: 503 });
		};
		const refusedClient = new CloudProjectsApiClient(async () => 'test-token', refusedFetch);
		await assert.rejects(refusedClient.write('/inbox/item-a/reply', { commandId: 'reply-a' }), (error: Error) =>
			error instanceof CloudProjectsApiError && !error.outcomeUnknown && error.code === 'inbox_delivery_failed');

		const rejectedClient = new CloudProjectsApiClient(async () => 'test-token', async () =>
			new Response(JSON.stringify({ status: 'rejected' }), { status: 200 }));
		await assert.rejects(rejectedClient.write('/sessions/session-a/commands', { commandId: 'command-a' }), (error: Error) =>
			error instanceof CloudProjectsApiError && !error.outcomeUnknown && error.code === 'rejected');
		assert.strictEqual(attempts, 1);
	});

	test('does not retry a stale repository write', async () => {
		let attempts = 0;
		const client = new CloudProjectsApiClient(async () => 'test-token', async () => {
			attempts++;
			return new Response(JSON.stringify({ error: { code: 'precondition_failed', message: 'Refresh the repository first.' } }), { status: 412 });
		});
		await assert.rejects(client.write('/projects/project-a/repositories/repository-a', { commandId: 'edit-a' }, {
			method: 'DELETE',
			headers: { 'If-Match': '"stale-revision"' },
		}), (error: Error) =>
			error instanceof CloudProjectsApiError && !error.outcomeUnknown && error.code === 'precondition_failed');
		assert.strictEqual(attempts, 1);
	});

	test('reports authorization failures clearly and identifies bare 404 gateway misses', async () => {
		const unauthorized = new CloudProjectsApiClient(async () => 'test-token', async () => new Response('', { status: 403 }));
		await assert.rejects(unauthorized.get('/projects'), (error: Error) =>
			error instanceof CloudProjectsApiError && error.code === 'not_authorized' && /Not authorized/u.test(error.message));

		const missingGateway = new CloudProjectsApiClient(async () => 'test-token', async () => new Response('not found', { status: 404 }));
		await assert.rejects(missingGateway.get('/projects'), (error: Error) =>
			error instanceof CloudProjectsApiError && error.code === 'gateway_miss');
	});
});
