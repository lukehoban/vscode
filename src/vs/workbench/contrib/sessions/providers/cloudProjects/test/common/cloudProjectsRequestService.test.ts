/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { newWriteableBufferStream, VSBuffer, VSBufferWriteableStream } from '../../../../../../../base/common/buffer.js';
import { CancellationToken } from '../../../../../../../base/common/cancellation.js';
import { CancellationError } from '../../../../../../../base/common/errors.js';
import { Emitter } from '../../../../../../../base/common/event.js';
import { ChannelClient, ChannelServer } from '../../../../../../../base/parts/ipc/common/ipc.js';
import { IHeaders } from '../../../../../../../base/parts/request/common/request.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CLOUD_PROJECTS_API_BASE_URL, CLOUD_PROJECTS_REQUEST_CHANNEL, CLOUD_PROJECTS_REQUEST_EVENT, CloudProjectsRequestChannel, CloudProjectsRequestMessage, ICloudProjectsRequester } from '../../../../../../../platform/cloudProjects/common/cloudProjectsRequestIpc.js';
import { CloudProjectsApiClient } from '../../common/cloudProjectsApi.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { createCloudProjectsFetch } from '../../common/cloudProjectsRequestService.js';

const url = `${CLOUD_PROJECTS_API_BASE_URL}/projects`;

type SentOptions = Parameters<ICloudProjectsRequester['request']>[0];

suite('Cloud Projects request service', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	/** The adapter connected to the channel through the real IPC serialization. */
	function create(respond: (body: VSBufferWriteableStream, options: SentOptions) => { statusCode: number; headers?: IHeaders } | Promise<never>) {
		const sent: { options: SentOptions; token: CancellationToken }[] = [];
		const toServer = store.add(new Emitter<VSBuffer>());
		const toClient = store.add(new Emitter<VSBuffer>());
		const client = store.add(new ChannelClient({ send: message => toServer.fire(message), onMessage: toClient.event }));
		const server = store.add(new ChannelServer({ send: message => queueMicrotask(() => toClient.fire(message)), onMessage: toServer.event }, 'test'));
		server.registerChannel(CLOUD_PROJECTS_REQUEST_CHANNEL, new CloudProjectsRequestChannel({
			request: async (options, token) => {
				sent.push({ options, token });
				const stream = newWriteableBufferStream();
				const { statusCode, headers } = await respond(stream, options);
				return { res: { statusCode, headers: headers ?? {} }, stream };
			},
		}));
		const fetch = createCloudProjectsFetch(client.getChannel(CLOUD_PROJECTS_REQUEST_CHANNEL));
		return { fetch, sent, server, api: new CloudProjectsApiClient(async () => 'secret-token', fetch) };
	}

	test('maps the status, headers and body of a response, whatever its type', async () => {
		const { fetch } = create(body => {
			body.end(VSBuffer.fromString('<html>busy</html>'));
			return { statusCode: 503, headers: { 'retry-after': '7', etag: '"a"', link: ['<1>', '<2>'] } };
		});
		const response = await fetch(url);
		assert.deepStrictEqual(
			[response.status, response.ok, response.headers.get('Retry-After'), response.headers.get('ETag'), response.headers.get('Link'), await response.text()],
			[503, false, '7', '"a"', '<1>, <2>', '<html>busy</html>'],
		);
	});

	test('supports responses without a body', async () => {
		for (const statusCode of [204, 304, 404]) {
			const { fetch } = create(body => {
				body.end();
				return { statusCode };
			});
			const response = await fetch(url);
			assert.deepStrictEqual([response.status, await response.text()], [statusCode, '']);
		}
	});

	test('sends text and binary bodies as they are and keeps the request out of logs and telemetry', async () => {
		const { api, sent } = create(body => {
			body.end(VSBuffer.fromString('{}'));
			return { statusCode: 200 };
		});
		await api.postRaw('images', 'image/png', new Uint8Array([0, 255, 128]));
		const { options } = sent[0];
		assert.deepStrictEqual({ ...options, binaryData: [...options.binaryData!] }, {
			type: 'POST',
			url: `${CLOUD_PROJECTS_API_BASE_URL}/images`,
			headers: { accept: 'application/json', authorization: 'Bearer secret-token', 'content-type': 'image/png' },
			binaryData: [0, 255, 128],
			disableCache: true,
			followRedirects: 0,
			logUrl: false,
			callSite: 'NO_FETCH_TELEMETRY',
		});
	});

	test('sends a write without retries once and reports a network failure as an unknown outcome', async () => {
		const { api, sent } = create(() => Promise.reject(new Error('net::ERR_CONNECTION_RESET')));
		await assert.rejects(
			api.write('secrets/A', { value: 'v' }, { idField: 'none', method: 'PUT', retries: 0 }),
			(error: CloudProjectsApiError) => error.code === 'unknown_outcome' && error.outcomeUnknown,
		);
		assert.strictEqual(sent.length, 1);
	});

	test('reports a response that is cut short as a network failure', async () => {
		const { fetch } = create(body => {
			body.write(VSBuffer.fromString('{"a":'));
			setTimeout(() => {
				body.error(new Error('net::ERR_CONTENT_LENGTH_MISMATCH'));
				body.end();
			}, 0);
			return { statusCode: 200 };
		});
		const response = await fetch(url);
		await assert.rejects(response.text(), TypeError);
	});

	test('keeps a cancellation of the request service a cancellation', async () => {
		const beforeResponse = create(() => Promise.reject(new CancellationError()));
		await assert.rejects(beforeResponse.api.write('secrets/A', {}, { idField: 'none', method: 'PUT' }), CancellationError);
		assert.strictEqual(beforeResponse.sent.length, 1);

		const duringBody = create(body => {
			setTimeout(() => {
				body.error(new CancellationError());
				body.end();
			}, 0);
			return { statusCode: 200 };
		});
		await assert.rejects(duringBody.api.write('secrets/A', {}, { idField: 'none', method: 'PUT' }), CancellationError);
		assert.strictEqual(duringBody.sent.length, 1);
	});

	test('aborts before the response, during the body, and without sending when already aborted', async () => {
		const pending = create(() => new Promise<never>(() => { }));
		const beforeResponse = new AbortController();
		const request = pending.fetch(url, { signal: beforeResponse.signal });
		await new Promise(resolve => setTimeout(resolve, 0));
		beforeResponse.abort();
		await assert.rejects(request, { name: 'AbortError' });
		assert.strictEqual(pending.sent[0].token.isCancellationRequested, true);

		const streaming = create(() => ({ statusCode: 200 }));
		const duringBody = new AbortController();
		const response = await streaming.fetch(url, { signal: duringBody.signal });
		const read = response.body!.getReader().read();
		duringBody.abort();
		await assert.rejects(read, { name: 'AbortError' });
		assert.strictEqual(streaming.sent[0].token.isCancellationRequested, true);

		await assert.rejects(streaming.fetch(url, { signal: AbortSignal.abort() }), { name: 'AbortError' });
		assert.strictEqual(streaming.sent.length, 1);
	});

	test('delivers each part of the body as it arrives', async () => {
		let body!: VSBufferWriteableStream;
		const { fetch } = create(stream => {
			body = stream;
			return { statusCode: 200 };
		});
		const reader = (await fetch(url)).body!.getReader();
		const parts: string[] = [];
		for (const part of ['one', 'two']) {
			body.write(VSBuffer.fromString(part));
			parts.push(VSBuffer.wrap((await reader.read()).value!).toString());
		}
		body.end();
		assert.deepStrictEqual([parts, (await reader.read()).done], [['one', 'two'], true]);
	});

	test('stops a download at the size limit', async () => {
		const { api, sent } = create(body => {
			body.write(VSBuffer.alloc(20));
			return { statusCode: 200 };
		});
		await assert.rejects(api.getBytes('file', 10), (error: CloudProjectsApiError) => error.code === 'content_too_large');
		assert.strictEqual(sent[0].token.isCancellationRequested, true);
	});

	test('refuses anything but the service', async () => {
		const { fetch, sent } = create(() => ({ statusCode: 200 }));
		for (const other of [
			'https://example.com/',
			'https://api.github.com/user',
			url.replace('https:', 'http:'),
			url.replace('api.github.com', 'api.github.com:8443'),
			url.replace('api.github.com', 'api.github.com.example.com'),
			`${CLOUD_PROJECTS_API_BASE_URL}x/projects`,
			`${CLOUD_PROJECTS_API_BASE_URL}/../../../user`,
			`${CLOUD_PROJECTS_API_BASE_URL}/%2e%2e/%2e%2e/%2e%2e/user`,
			`${CLOUD_PROJECTS_API_BASE_URL}/..%2f..%2f..%2fuser`,
			`${CLOUD_PROJECTS_API_BASE_URL}/..%5cuser`,
		]) {
			await assert.rejects(fetch(other), (error: Error) => !(error instanceof TypeError), other);
		}
		assert.strictEqual(sent.length, 0);
	});

	test('refuses user info in the process that sends the request', () => {
		const messages: unknown[] = [];
		const channel = new CloudProjectsRequestChannel({ request: async () => { throw new Error('sent'); } });
		store.add(channel.listen(undefined, CLOUD_PROJECTS_REQUEST_EVENT, ['GET', url.replace('https://', 'https://user:password@'), [], undefined])(message => messages.push(message)));
		assert.deepStrictEqual(messages, [[CloudProjectsRequestMessage.Refused]]);
	});

	test('cancels pending requests when the window goes away', async () => {
		const { fetch, sent, server } = create(() => new Promise<never>(() => { }));
		const controller = new AbortController();
		const request = fetch(url, { signal: controller.signal });
		await new Promise(resolve => setTimeout(resolve, 0));
		server.dispose();
		assert.strictEqual(sent[0].token.isCancellationRequested, true);
		controller.abort();
		await assert.rejects(request, { name: 'AbortError' });
	});
});
