/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiClient, type CloudProjectsFetch } from '../../common/cloudProjectsApi.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { CloudProjectsDataClient, ICloudProjectsDataProvider } from '../../common/cloudProjectsDataClient.js';
import { ICloudProjectSessionClose } from '../../common/cloudProjectsDataModels.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { CloudProjectsWorkersModel } from '../../common/cloudProjectsWorkersModel.js';
import { CloudProjectsWriteStatus, runCloudProjectsWrite } from '../../common/cloudProjectsWriteRunner.js';

suite('Cloud Projects Close and adding repositories', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	test('Close posts the command identifier only, to the close route, and counts what was released', async () => {
		const requests: { method: string; url: string; body: unknown; ifMatch: string | null }[] = [];
		const fetcher: CloudProjectsFetch = async (input, init) => {
			requests.push({ method: init?.method ?? 'GET', url: String(input).replace('https://api.github.com/takeoff/api/v1/', ''), body: JSON.parse(String(init?.body)), ifMatch: new Headers(init?.headers).get('If-Match') });
			return new Response(JSON.stringify({ version: 2, commandId: 'c1', sessionId: 's1', action: 'archive', archived: true, released: [{ kind: 'issue', number: 4 }, { kind: 'pull_request', ref: 'r' }] }));
		};
		const client = new CloudProjectsDataClient(new CloudProjectsApiClient(async () => 'token', fetcher));
		const result = await client.closeSession('s1', { commandId: 'c1' });
		assert.deepStrictEqual({ requests, result }, { requests: [{ method: 'POST', url: 'sessions/s1/close', body: { commandId: 'c1' }, ifMatch: null }], result: { archived: true, releasedCount: 2 } });
	});

	function createModel(failures: (CloudProjectsApiError | undefined)[]) {
		const commandIds: string[] = [];
		let reads = 0;
		const provider = new Proxy(new CloudProjectsMockDataClient(), {
			get(target, property, receiver) {
				if (property === 'closeSession') {
					return async (_sessionId: string, options?: { commandId?: string }): Promise<ICloudProjectSessionClose> => {
						commandIds.push(options?.commandId ?? '');
						const failure = failures.shift();
						if (failure) {
							throw failure;
						}
						return { archived: true, releasedCount: 0 };
					};
				}
				if (property === 'listProjectWorkers') {
					return async () => { reads++; return { workers: [], complete: true }; };
				}
				const value = Reflect.get(target, property, receiver);
				return typeof value === 'function' ? value.bind(target) : value;
			}
		}) as ICloudProjectsDataProvider;
		return { model: store.add(new CloudProjectsWorkersModel(provider, 'coordinator', 'project')), commandIds, reads: () => reads };
	}

	test('Close succeeding with nothing released is done, and the sessions are read again', async () => {
		const { model, reads } = createModel([]);
		assert.deepStrictEqual({ outcome: await model.close({ sessionId: 's' }), reads: reads() }, { outcome: { kind: 'done', notice: 'Session closed. It held no issues or pull requests.' }, reads: 1 });
	});

	test('an incomplete Close is resent with the same identifier, an unknown outcome too, and a refusal gets a new one', async () => {
		const incomplete = new CloudProjectsApiError('x', 'session_close_incomplete', 503, true);
		const lost = new CloudProjectsApiError('x', 'unknown_outcome', undefined, true);
		const { model, commandIds } = createModel([incomplete, lost, new CloudProjectsApiError('x', 'session_restored', 409, false)]);
		const outcomes = [await model.close({ sessionId: 's' }), await model.close({ sessionId: 's' }), await model.close({ sessionId: 's' }), await model.close({ sessionId: 's' })];
		assert.deepStrictEqual({
			kinds: outcomes.map(outcome => outcome.kind),
			message: outcomes[0].kind === 'failed' ? outcomes[0].message : undefined,
			sameThenSame: commandIds[0] === commandIds[1] && commandIds[1] === commandIds[2],
			newAfterRefusal: commandIds[3] !== commandIds[2],
		}, {
			kinds: ['failed', 'unknown', 'stale', 'done'],
			message: 'The session is archived, but some of its issues or pull requests are still held. Close it again to release them.',
			sameThenSame: true,
			newAfterRefusal: true,
		});
	});

	test('a 404 without an error body means Close is not available, and one with a body only refreshes', async () => {
		const { model } = createModel([new CloudProjectsApiError('x', 'gateway_miss', 404, false), new CloudProjectsApiError('x', 'session_not_found', 404, false)]);
		const first = await model.close({ sessionId: 's' });
		const second = await model.close({ sessionId: 's' });
		assert.deepStrictEqual([first.kind === 'failed' ? first.message : first.kind, second.kind], [`Close isn't available.`, 'stale']);
	});

	test('adding a repository that cannot be connected says what happened and does not resend', async () => {
		const errors: string[] = [];
		const ui = { confirmRetryAfterUnknownOutcome: async () => true, showError: (message: string) => errors.push(message) };
		let sent = 0;
		const results = [];
		for (const status of [422, 409]) {
			results.push((await runCloudProjectsWrite(ui, 'Adding', async () => { sent++; throw new CloudProjectsApiError('x', 'project_repository_not_connected', status, false); })).status);
		}
		assert.deepStrictEqual({ sent, results, errors }, {
			sent: 2,
			results: [CloudProjectsWriteStatus.Failed, CloudProjectsWriteStatus.Failed],
			errors: [
				`Adding was not applied. Your GitHub access can't read the repository, so nothing changed.`,
				'Adding was not applied. Connecting the repository failed. Try again.',
			],
		});
	});
});
