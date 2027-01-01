/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { VSBuffer } from '../../../../../../base/common/buffer.js';
import { CancellationError } from '../../../../../../base/common/errors.js';
import { DisposableStore, toDisposable } from '../../../../../../base/common/lifecycle.js';
import { IChannel } from '../../../../../../base/parts/ipc/common/ipc.js';
import { localize } from '../../../../../../nls.js';
import { CLOUD_PROJECTS_REQUEST_EVENT, CloudProjectsRequestArgs, CloudProjectsRequestEvent, CloudProjectsRequestMessage } from '../../../../../../platform/cloudProjects/common/cloudProjectsRequestIpc.js';
import { createDecorator } from '../../../../../../platform/instantiation/common/instantiation.js';
import type { CloudProjectsFetch } from './cloudProjectsApi.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';

export const ICloudProjectsRequestService = createDecorator<ICloudProjectsRequestService>('cloudProjectsRequestService');

/** Sends the requests of every Cloud Projects client. */
export interface ICloudProjectsRequestService {
	readonly _serviceBrand: undefined;
	/** Behaves like the global `fetch`, which cannot reach the service from a window. Safe to pass around unbound. */
	readonly fetch: CloudProjectsFetch;
}

/** For the web, where no other process can send the requests. */
export class UnsupportedCloudProjectsRequestService implements ICloudProjectsRequestService {
	declare readonly _serviceBrand: undefined;

	readonly fetch: CloudProjectsFetch = async () => {
		throw new CloudProjectsApiError(
			localize('cloudProjects.desktopOnly', "Cloud Projects is only available in VS Code for desktop."),
			'unsupported_platform',
			undefined,
			false,
		);
	};
}

/**
 * A `fetch` over the channel to the shared process. As with the global `fetch`, a `TypeError` means that no response
 * arrived, an aborted signal rejects with its reason, and the body is streamed.
 */
export function createCloudProjectsFetch(channel: Pick<IChannel, 'listen'>): CloudProjectsFetch {
	return async (input, init) => {
		const request = new Request(input, init);
		const { signal } = request;
		signal.throwIfAborted();
		const body = request.body ? VSBuffer.wrap(new Uint8Array(await request.arrayBuffer())) : undefined;
		signal.throwIfAborted();

		const args: CloudProjectsRequestArgs = [request.method, request.url, [...request.headers], body];
		return new Promise<Response>((resolve, reject) => {
			const store = new DisposableStore();
			let controller: ReadableStreamDefaultController<Uint8Array> | undefined;
			const fail = (error: unknown) => {
				store.dispose();
				reject(error);
				controller?.error(error);
			};
			const onAbort = () => fail(signal.reason);
			signal.addEventListener('abort', onAbort);
			store.add(toDisposable(() => signal.removeEventListener('abort', onAbort)));

			store.add(channel.listen<CloudProjectsRequestEvent>(CLOUD_PROJECTS_REQUEST_EVENT, args)(message => {
				switch (message[0]) {
					case CloudProjectsRequestMessage.Head: {
						const [, status, headers] = message;
						try {
							// A `Response` with one of these statuses may not have a body.
							if (status === 204 || status === 205 || status === 304) {
								resolve(new Response(null, { status, headers }));
								store.dispose();
								return;
							}
							resolve(new Response(new ReadableStream<Uint8Array>({
								start: c => { controller = c; },
								cancel: () => store.dispose(),
							}), { status, headers }));
						} catch {
							fail(new TypeError('Invalid response'));
						}
						break;
					}
					case CloudProjectsRequestMessage.Data:
						controller?.enqueue(message[1].buffer);
						break;
					case CloudProjectsRequestMessage.End:
						store.dispose();
						controller?.close();
						break;
					case CloudProjectsRequestMessage.NetworkError:
						fail(new TypeError('Failed to fetch'));
						break;
					case CloudProjectsRequestMessage.Cancelled:
						fail(new CancellationError());
						break;
					case CloudProjectsRequestMessage.Refused:
						fail(new Error('Not a Cloud Projects request'));
						break;
				}
			}));
		});
	};
}
