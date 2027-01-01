/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { asGitHubAccount } from '../../../../../../base/common/defaultAccount.js';
import { localize } from '../../../../../../nls.js';
import { CLOUD_PROJECTS_API_BASE_URL } from '../../../../../../platform/cloudProjects/common/cloudProjectsRequestIpc.js';
import { IDefaultAccountService } from '../../../../../../platform/defaultAccount/common/defaultAccount.js';
import { IAuthenticationService } from '../../../../../services/authentication/common/authentication.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';

export type CloudProjectsAccessTokenProvider = () => Promise<string>;
export type CloudProjectsFetch = (input: RequestInfo | URL, init?: RequestInit) => Promise<Response>;

export interface ICloudProjectsWriteOptions {
	/** The body field holding the idempotency identifier, or `none` for a write the service accepts again as it is. */
	readonly idField?: 'commandId' | 'requestId' | 'none';
	/** Returns a body whose `status` is `rejected` instead of throwing, for writes that report it as a settled outcome. */
	readonly returnRejectedBody?: boolean;
	/** Sends no body, for a DELETE. The idempotency check is skipped as well. */
	readonly omitBody?: boolean;
	readonly method?: 'POST' | 'PUT' | 'PATCH' | 'DELETE';
	readonly headers?: Readonly<Record<string, string>>;
	/** Error codes that are definite refusals even though the status suggests an unknown outcome; these are not retried. */
	readonly refusalCodes?: readonly string[];
	/** Number of additional attempts after an unknown outcome. Each attempt reuses the same serialized body. */
	readonly retries?: number;
	/** How long one attempt may take before it is given up as an unknown outcome and sent again. There is no limit when omitted. */
	readonly timeoutMs?: number;
}

function getErrorEnvelope(value: unknown): { code: string; message: string } | undefined {
	if (typeof value !== 'object' || value === null || Array.isArray(value)) {
		return undefined;
	}
	const error = (value as { error?: unknown }).error;
	if (typeof error !== 'object' || error === null || Array.isArray(error)) {
		return undefined;
	}
	const record = error as { code?: unknown; message?: unknown };
	return typeof record.code === 'string' && typeof record.message === 'string'
		? { code: record.code, message: record.message }
		: undefined;
}

/** Like `response.text()`, which reports every failure of the body, a cancellation included, as a `TypeError`. */
async function readText(response: Response): Promise<string> {
	const reader = response.body?.getReader();
	const decoder = new TextDecoder();
	let text = '';
	for (let part = await reader?.read(); reader && part && !part.done; part = await reader.read()) {
		text += decoder.decode(part.value, { stream: true });
	}
	return text + decoder.decode();
}

async function parseResponseBody(response: Response): Promise<{ body: unknown; invalid: boolean }> {
	const text = await readText(response);
	if (!text) {
		return { body: undefined, invalid: false };
	}
	try {
		return { body: JSON.parse(text) as unknown, invalid: false };
	} catch {
		return { body: undefined, invalid: true };
	}
}

/** `Retry-After` is either a number of seconds or an HTTP date. */
function parseRetryAfterMs(value: string | null): number | undefined {
	if (!value) {
		return undefined;
	}
	const seconds = Number(value);
	if (Number.isFinite(seconds) && seconds >= 0) {
		return seconds * 1000;
	}
	const date = Date.parse(value);
	return Number.isNaN(date) ? undefined : Math.max(0, date - Date.now());
}

/** An unknown outcome is resent at most twice, each time after at least this long, within this total wait. */
const maxResends = 2;
const minResendDelayMs = 400;
const maxResendWaitMs = 10_000;
const maxGatewayMissRetries = 2;
const maxLoggedRefusals = 50;

/** Only a short identifier is taken from a response, so nothing else the service sent can end up in a log or a label. */
function getIdentifier(value: unknown): string | undefined {
	return typeof value === 'string' && /^[A-Za-z0-9_.:-]{1,64}$/.test(value) ? value : undefined;
}

function getServerCode(body: unknown): string | undefined {
	const error = typeof body === 'object' && body !== null ? (body as { error?: unknown }).error : undefined;
	return typeof error === 'object' && error !== null ? getIdentifier((error as { code?: unknown }).code) : undefined;
}

/** Who refused: the service answers with an `error` object, GitHub itself with a top-level `message`. The message is never read out. */
function getRefusalSource(body: unknown): 'service' | 'github' | 'unknown' {
	if (typeof body !== 'object' || body === null) {
		return 'unknown';
	}
	const { error, message } = body as { error?: unknown; message?: unknown };
	if (typeof error === 'object' && error !== null) {
		return 'service';
	}
	return typeof message === 'string' ? 'github' : 'unknown';
}

/** Only the names of OAuth scopes are kept from a header. */
function getScopeNames(response: Response, header: string): string | undefined {
	const names = (response.headers.get(header) ?? '').split(',').map(name => name.trim()).filter(name => /^[a-z_:]+$/.test(name));
	return names.length ? names.join(',') : undefined;
}

function getRequestId(response: Response): string | undefined {
	return getIdentifier(response.headers.get('X-GitHub-Request-Id') ?? response.headers.get('X-Request-Id'));
}

/** The words of the paths of the service. Any other segment is an identifier and is replaced before a path is logged. */
const knownPathSegments = new Set([
	'projects', 'repositories', 'automations', 'automation-runs', 'automation-proposals', 'automation-trigger-catalog', 'automation-trigger-validation',
	'artifacts', 'inbox', 'sessions', 'workers', 'environments', 'credentials', 'revisions', 'runs', 'outputs', 'usage', 'enabled', 'stop', 'dismiss',
	'settings', 'selectors', 'preview', 'commands', 'copilot-models', 'user', 'memory', 'capacity', 'digest', 'activity', 'archive', 'rename', 'reply',
	'reconnect', 'open', 'snooze', 'grant', 'live', 'connectors', 'connection', 'system-agents', 'multiplayer', 'attachments', 'receipts', 'looked',
	'catalog', 'events', 'messages', 'history', 'chat', 'appearance', 'autonomy', 'ensure-ready', 'recovery', 'restore', 'worker-limit', 'state',
	'replacement', 'abort', 'content', 'proposals', 'close', 'factory-kits', 'apply',
]);

/** The path of a request without its query, with every identifier replaced, for a log line. */
export function describeCloudProjectsPathForLog(path: string): string {
	return path.split('?')[0].split('/').filter(segment => segment).map(segment => knownPathSegments.has(segment) ? segment : ':id').join('/');
}

function createHttpError(response: Response, body: unknown, outcomeUnknown: boolean): CloudProjectsApiError {
	if (response.status === 403 && getErrorEnvelope(body)?.code === 'person_token_required') {
		return new CloudProjectsApiError(
			localize('cloudProjects.personTokenRequired', "This can't be done from VS Code yet. Use the web."),
			'person_token_required',
			response.status,
			false,
			undefined,
			undefined,
			'person_token_required',
			getRequestId(response),
		);
	}
	if (response.status === 401 || response.status === 403) {
		return new CloudProjectsApiError(
			localize('cloudProjects.notAuthorized', "Not authorized to access Cloud Projects. Check that your signed-in GitHub account has access."),
			'not_authorized',
			response.status,
			false,
			undefined,
			undefined,
			getServerCode(body),
			getRequestId(response),
		);
	}
	const envelope = getErrorEnvelope(body);
	if (response.status === 404 && !envelope) {
		return new CloudProjectsApiError(
			localize('cloudProjects.gatewayMiss', "The Cloud Projects service could not be reached."),
			'gateway_miss',
			response.status,
			false,
		);
	}
	if (envelope?.code === 'inbox_delivery_failed') {
		return new CloudProjectsApiError(envelope.message, envelope.code, response.status, false, undefined, body);
	}
	return new CloudProjectsApiError(
		envelope?.message ?? localize('cloudProjects.httpFailure', "Cloud Projects request failed with status {0}.", response.status),
		envelope?.code ?? `http_${response.status}`,
		response.status,
		outcomeUnknown,
		parseRetryAfterMs(response.headers.get('Retry-After')),
		body,
	);
}

/** Provides the selected VS Code GitHub sign-in token without requesting additional OAuth scopes. */
export function createCloudProjectsAccessTokenProvider(
	authenticationService: IAuthenticationService,
	defaultAccountService: IDefaultAccountService,
): CloudProjectsAccessTokenProvider {
	return async () => {
		const account = asGitHubAccount(defaultAccountService.currentDefaultAccount ?? await defaultAccountService.getDefaultAccount());
		if (!account || account.authenticationProvider.id !== 'github') {
			throw new CloudProjectsApiError(
				localize('cloudProjects.signInRequired', "Sign in to GitHub in VS Code to use Cloud Projects."),
				'not_signed_in',
				undefined,
				false,
			);
		}
		const sessions = await authenticationService.getSessions('github', [], { silent: true });
		const session = sessions.find(candidate => candidate.id === account.sessionId);
		if (!session) {
			throw new CloudProjectsApiError(
				localize('cloudProjects.signInRequired', "Sign in to GitHub in VS Code to use Cloud Projects."),
				'not_signed_in',
				undefined,
				false,
			);
		}
		return session.accessToken;
	};
}

/**
 * HTTP transport for the Cloud Projects service. The access token provider and
 * fetch implementation are injectable so callers can use a different service
 * credential or deterministic tests without changing request behavior.
 */
export class CloudProjectsApiClient {
	/** The refusals that were logged since a request last succeeded, so that a refresh refused the same way again does not fill the log. */
	private readonly _loggedRefusals = new Set<string>();

	constructor(
		private readonly getAccessToken: CloudProjectsAccessTokenProvider,
		private readonly fetcher: CloudProjectsFetch,
		private readonly baseUrl = CLOUD_PROJECTS_API_BASE_URL,
		private readonly logger?: { warn(message: string): void },
	) { }

	/** Builds the error of a failed response and, for a 401 or 403, logs what was refused without any credential, header value, body or name. */
	private _httpError(method: string, path: string, response: Response, body: unknown, outcomeUnknown: boolean): CloudProjectsApiError {
		const error = createHttpError(response, body, outcomeUnknown);
		if (response.status === 401 || response.status === 403) {
			const refusal = `${method} ${describeCloudProjectsPathForLog(path)} status=${response.status} code=${error.serverCode ?? 'none'}`;
			if (!this._loggedRefusals.has(refusal)) {
				if (this._loggedRefusals.size >= maxLoggedRefusals) {
					this._loggedRefusals.clear();
				}
				this._loggedRefusals.add(refusal);
				const scopes = getScopeNames(response, 'X-OAuth-Scopes');
				const acceptedScopes = getScopeNames(response, 'X-Accepted-OAuth-Scopes');
				const details = [
					`source=${getRefusalSource(body)}`,
					error.requestId ? `requestId=${error.requestId}` : undefined,
					scopes ? `scopes=${scopes}` : undefined,
					acceptedScopes ? `acceptedScopes=${acceptedScopes}` : undefined,
					/^required/i.test(response.headers.get('X-GitHub-SSO') ?? '') ? 'sso=required' : undefined,
				].filter(detail => detail);
				this.logger?.warn(`Cloud Projects request refused: ${refusal} ${details.join(' ')}`);
			}
		}
		return error;
	}

	async get<T>(path: string): Promise<T> {
		const { response, body, invalid } = await this._readJson(path);
		if (!response.ok) {
			throw this._httpError('GET', path, response, body, false);
		}
		if (invalid) {
			throw new CloudProjectsApiError(
				localize('cloudProjects.invalidResponse', "The Cloud Projects service returned an invalid response."),
				'invalid_response',
				response.status,
				false,
			);
		}
		return body as T;
	}

	/**
	 * Reads a binary resource, stopping as soon as it is larger than `maxBytes` so an oversized body is never held in memory.
	 * The content type is whatever the service declared; callers decide how far to trust it.
	 */
	async getBytes(path: string, maxBytes: number): Promise<{ readonly bytes: Uint8Array; readonly contentType: string | undefined; readonly etag: string | undefined }> {
		const token = await this.getAccessToken();
		const response = await this.fetcher(this._url(path), {
			method: 'GET',
			headers: { Accept: '*/*', Authorization: `Bearer ${token}` },
		});
		const contentRange = response.headers.get('Content-Range');
		if (response.status === 416 && (!contentRange || /^bytes \*\/0$/.test(contentRange.trim()))) {
			// An empty file can answer a range read this way; it holds no bytes. Any other 416 is an error.
			return { bytes: new Uint8Array(0), contentType: response.headers.get('Content-Type') ?? undefined, etag: response.headers.get('ETag') ?? undefined };
		}
		if (!response.ok) {
			const { body } = await parseResponseBody(response);
			throw this._httpError('GET', path, response, body, false);
		}
		const tooLarge = () => new CloudProjectsApiError(
			localize('cloudProjects.tooLarge', "This file is too large to open here."),
			'content_too_large',
			response.status,
			false,
		);
		const declared = Number(response.headers.get('Content-Length'));
		if (Number.isFinite(declared) && declared > maxBytes) {
			await response.body?.cancel();
			throw tooLarge();
		}
		const chunks: Uint8Array[] = [];
		let total = 0;
		const reader = response.body?.getReader();
		if (reader) {
			for (; ;) {
				const { done, value } = await reader.read();
				if (done) {
					break;
				}
				total += value.byteLength;
				if (total > maxBytes) {
					await reader.cancel();
					throw tooLarge();
				}
				chunks.push(value);
			}
		} else {
			const whole = new Uint8Array(await response.arrayBuffer());
			if (whole.byteLength > maxBytes) {
				throw tooLarge();
			}
			chunks.push(whole);
			total = whole.byteLength;
		}
		const bytes = new Uint8Array(total);
		let offset = 0;
		for (const chunk of chunks) {
			bytes.set(chunk, offset);
			offset += chunk.byteLength;
		}
		return { bytes, contentType: response.headers.get('Content-Type') ?? undefined, etag: response.headers.get('ETag') ?? undefined };
	}

	/** Reads a resource together with its `ETag`, which a later conditional write sends as `If-Match`. */
	async getWithEtag<T>(path: string): Promise<{ readonly body: T; readonly etag: string | undefined }> {
		const { response, body, invalid } = await this._readJson(path);
		if (!response.ok) {
			throw this._httpError('GET', path, response, body, false);
		}
		if (invalid) {
			throw new CloudProjectsApiError(
				localize('cloudProjects.invalidResponse', "The Cloud Projects service returned an invalid response."),
				'invalid_response',
				response.status,
				false,
			);
		}
		return { body: body as T, etag: response.headers.get('ETag') ?? undefined };
	}

	/**
	 * Sends a JSON write with a stable idempotency identifier. Network failures,
	 * timeouts, and server failures are retried with the identical serialized body.
	 */
	async write<T>(path: string, body: Readonly<Record<string, unknown>>, options: ICloudProjectsWriteOptions = {}): Promise<T> {
		const idField = options.idField ?? 'commandId';
		const method = options.method ?? 'POST';
		if (idField !== 'none' && !options.omitBody && (typeof body[idField] !== 'string' || !body[idField])) {
			throw new TypeError(`Cloud Projects writes require a non-empty ${idField}.`);
		}
		const serializedBody = options.omitBody ? undefined : JSON.stringify(body);
		const requestedRetries = options.retries;
		const retries = requestedRetries !== undefined && Number.isSafeInteger(requestedRetries) && requestedRetries >= 0
			? Math.min(requestedRetries, maxResends)
			: maxResends;
		let waited = 0;
		let gatewayMisses = 0;
		/** Waits before resending an unknown outcome; `false` when the budget of resends or time is used up. */
		const waitToResend = async (attempt: number, retryAfterMs: number | undefined): Promise<boolean> => {
			if (attempt >= retries) {
				return false;
			}
			const delay = Math.max(minResendDelayMs, retryAfterMs ?? 0);
			if (waited + delay > maxResendWaitMs) {
				return false;
			}
			waited += delay;
			await new Promise<void>(resolve => setTimeout(resolve, delay));
			return true;
		};
		const token = await this.getAccessToken();
		const headers = new Headers(options.headers);
		headers.set('Accept', 'application/json');
		headers.set('Authorization', `Bearer ${token}`);
		if (!options.omitBody) {
			headers.set('Content-Type', 'application/json');
		}

		for (let attempt = 0; ; attempt++) {
			let response: Response;
			let parsedBody: { body: unknown; invalid: boolean };
			const controller = options.timeoutMs ? new AbortController() : undefined;
			const timer = controller ? setTimeout(() => controller.abort(), options.timeoutMs) : undefined;
			try {
				response = await this.fetcher(this._url(path), {
					method,
					headers,
					body: serializedBody,
					signal: controller?.signal,
				});
				parsedBody = await parseResponseBody(response);
			} catch (error) {
				if (!(error instanceof TypeError) && !controller?.signal.aborted) {
					throw error;
				}
				if (await waitToResend(attempt, undefined)) {
					continue;
				}
				throw new CloudProjectsApiError(
					localize('cloudProjects.unknownOutcome', "The request outcome is unknown. Retry with the same command identifier."),
					'unknown_outcome',
					undefined,
					true,
				);
			} finally {
				clearTimeout(timer);
			}

			const responseBody = parsedBody.body;
			if (response.ok) {
				if (parsedBody.invalid) {
					const error = new CloudProjectsApiError(
						localize('cloudProjects.invalidResponse', "The Cloud Projects service returned an invalid response."),
						'invalid_response',
						response.status,
						true,
					);
					if (await waitToResend(attempt, undefined)) {
						continue;
					}
					throw error;
				}
				if (typeof responseBody === 'object' && responseBody !== null && !Array.isArray(responseBody)
					&& (responseBody as { status?: unknown }).status === 'rejected' && !options.returnRejectedBody) {
					const envelope = getErrorEnvelope(responseBody);
					throw new CloudProjectsApiError(
						envelope?.message ?? localize('cloudProjects.writeRejected', "The Cloud Projects request was rejected."),
						envelope?.code ?? 'rejected',
						response.status,
						false,
					);
				}
				return responseBody as T;
			}

			const unknownOutcome = response.status === 408 || response.status >= 500;
			const error = this._httpError(method, path, response, responseBody, unknownOutcome);
			if (error.code === 'gateway_miss' && retries > 0 && gatewayMisses < maxGatewayMissRetries) {
				// A 404 without an error body never reached the service, so it is sent again at once (unless the caller asked for a single send).
				gatewayMisses++;
				attempt--;
				continue;
			}
			if (error.outcomeUnknown && !options.refusalCodes?.includes(error.code) && await waitToResend(attempt, error.retryAfterMs)) {
				continue;
			}
			throw error;
		}
	}

	async postRaw<T>(path: string, contentType: string, body: Uint8Array): Promise<T> {
		const token = await this.getAccessToken();
		const response = await this.fetcher(this._url(path), {
			method: 'POST',
			headers: { Accept: 'application/json', Authorization: `Bearer ${token}`, 'Content-Type': contentType },
			body: body as BodyInit,
		});
		const { body: responseBody, invalid } = await parseResponseBody(response);
		if (!response.ok) {
			throw this._httpError('POST', path, response, responseBody, false);
		}
		if (invalid) {
			throw new CloudProjectsApiError(
				localize('cloudProjects.invalidResponse', "The Cloud Projects service returned an invalid response."),
				'invalid_response',
				response.status,
				false,
			);
		}
		return responseBody as T;
	}

	/** A JSON read; a 404 without an error body is a gateway miss and is read again at once, up to twice. */
	private async _readJson(path: string): Promise<{ response: Response; body: unknown; invalid: boolean }> {
		const token = await this.getAccessToken();
		for (let misses = 0; ; misses++) {
			const response = await this.fetcher(this._url(path), {
				method: 'GET',
				headers: { Accept: 'application/json', Authorization: `Bearer ${token}` },
			});
			const parsed = await parseResponseBody(response);
			if (response.status === 404 && !getErrorEnvelope(parsed.body) && misses < maxGatewayMissRetries) {
				continue;
			}
			if (response.ok) {
				this._loggedRefusals.clear();
			}
			return { response, ...parsed };
		}
	}

	private _url(path: string): string {
		return `${this.baseUrl.replace(/\/+$/u, '')}/${path.replace(/^\/+/u, '')}`;
	}
}
