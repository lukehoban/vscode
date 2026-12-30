/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { VSBuffer } from '../../../base/common/buffer.js';
import { CancellationToken, CancellationTokenSource } from '../../../base/common/cancellation.js';
import { isCancellationError } from '../../../base/common/errors.js';
import { Emitter, Event } from '../../../base/common/event.js';
import { listenStream } from '../../../base/common/stream.js';
import { IServerChannel } from '../../../base/parts/ipc/common/ipc.js';
import { IRequestContext, IRequestOptions } from '../../../base/parts/request/common/request.js';

export const CLOUD_PROJECTS_API_BASE_URL = 'https://api.github.com/takeoff/api/v1';

export const CLOUD_PROJECTS_REQUEST_CHANNEL = 'cloudProjectsRequest';

/** Listening to this event sends one request; disposing the listener cancels it. */
export const CLOUD_PROJECTS_REQUEST_EVENT = 'request';

export const enum CloudProjectsRequestMessage {
	/** The status and the headers, before any of the body. */
	Head = 0,
	Data = 1,
	End = 2,
	/** No (complete) response arrived, so whether the service handled the request is unknown. */
	NetworkError = 3,
	Cancelled = 4,
	/** The request was refused here and never sent. */
	Refused = 5,
}

// Messages are arrays because the IPC layer keeps a `VSBuffer` intact as an element of an array, but not in an object.
export type CloudProjectsRequestEvent =
	| [CloudProjectsRequestMessage.Head, number, [name: string, value: string][]]
	| [CloudProjectsRequestMessage.Data, VSBuffer]
	| [CloudProjectsRequestMessage.End | CloudProjectsRequestMessage.NetworkError | CloudProjectsRequestMessage.Cancelled | CloudProjectsRequestMessage.Refused];

export type CloudProjectsRequestArgs = [method: string, url: string, headers: [name: string, value: string][], body: VSBuffer | undefined];

/** The part of the request service of the shared process that {@link CloudProjectsRequestChannel} uses. */
export interface ICloudProjectsRequester {
	request(options: IRequestOptions & { binaryData?: Uint8Array }, token: CancellationToken): Promise<IRequestContext>;
}

/**
 * Sends the requests of Cloud Projects from the shared process and streams the responses back. A window cannot send
 * them itself: the service does not answer the CORS preflight that an `Authorization` header causes.
 */
export class CloudProjectsRequestChannel implements IServerChannel {
	constructor(private readonly requester: ICloudProjectsRequester) { }

	call<T>(_ctx: unknown, command: string): Promise<T> {
		throw new Error(`Call not found: ${command}`);
	}

	listen<T>(_ctx: unknown, event: string, args: CloudProjectsRequestArgs): Event<T> {
		if (event !== CLOUD_PROJECTS_REQUEST_EVENT) {
			throw new Error(`Event not found: ${event}`);
		}
		const cts = new CancellationTokenSource();
		const emitter = new Emitter<CloudProjectsRequestEvent>({
			onDidAddFirstListener: () => { void this._send(args, message => emitter.fire(message), cts.token); },
			onDidRemoveLastListener: () => cts.dispose(true),
		});
		return emitter.event as Event<unknown> as Event<T>;
	}

	private async _send([method, requestUrl, headers, body]: CloudProjectsRequestArgs, fire: (message: CloudProjectsRequestEvent) => void, token: CancellationToken): Promise<void> {
		const url = getAllowedUrl(requestUrl);
		if (!url) {
			fire([CloudProjectsRequestMessage.Refused]);
			return;
		}
		const fail = (error: unknown) => {
			if (!token.isCancellationRequested) {
				fire([isCancellationError(error) ? CloudProjectsRequestMessage.Cancelled : CloudProjectsRequestMessage.NetworkError]);
			}
		};
		try {
			const context = await this.requester.request({
				type: method,
				url,
				headers: Object.fromEntries(headers),
				binaryData: body?.buffer,
				disableCache: true,
				// A redirected write would be sent a second time.
				followRedirects: method === 'GET' ? undefined : 0,
				logUrl: false,
				callSite: 'NO_FETCH_TELEMETRY',
			}, token);
			if (token.isCancellationRequested) {
				return;
			}
			const responseHeaders: [string, string][] = [];
			for (const [name, value] of Object.entries(context.res.headers)) {
				for (const item of Array.isArray(value) ? value : [value]) {
					if (item !== undefined) {
						responseHeaders.push([name, item]);
					}
				}
			}
			fire([CloudProjectsRequestMessage.Head, context.res.statusCode ?? 0, responseHeaders]);
			listenStream(context.stream, {
				onData: data => fire([CloudProjectsRequestMessage.Data, data]),
				onError: fail,
				onEnd: () => fire([CloudProjectsRequestMessage.End]),
			}, token);
		} catch (error) {
			fail(error);
		}
	}
}

/** The normalized URL when it is one of the service, so a window cannot use the channel to reach anything else. */
function getAllowedUrl(value: string): string | undefined {
	try {
		const url = new URL(value);
		const base = new URL(CLOUD_PROJECTS_API_BASE_URL);
		// `URL` resolves dot segments, except next to an encoded slash.
		const traverses = decodeURIComponent(url.pathname).split(/[\\/]/).includes('..');
		return url.origin === base.origin && !url.username && !url.password && url.pathname.startsWith(`${base.pathname}/`) && !traverses ? url.href : undefined;
	} catch {
		return undefined;
	}
}
