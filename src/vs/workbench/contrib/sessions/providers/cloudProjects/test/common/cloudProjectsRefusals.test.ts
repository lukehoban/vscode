/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiClient, describeCloudProjectsPathForLog } from '../../common/cloudProjectsApi.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { describeCloudProjectsRefusal } from '../../common/cloudProjectsModel.js';
import { classifyCloudProjectsError, CloudProjectErrorKind } from '../../common/cloudProjectsManagement.js';

suite('Cloud Projects refused requests', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	const secretToken = 'ghu_secretTokenValue123';

	function createClient(respond: () => Response, logs: string[]) {
		return new CloudProjectsApiClient(async () => secretToken, async () => respond(), undefined, { warn: message => logs.push(message) });
	}

	test('a 401 and a 403 keep the status and the code of the service next to the classification', async () => {
		const results: unknown[] = [];
		for (const [status, code] of [[401, 'bad_credentials'], [403, 'forbidden'], [403, 'person_token_required']] as const) {
			const client = createClient(() => new Response(JSON.stringify({ error: { code, message: 'secret message for project Acme' } }), { status }), []);
			const error = await client.get('/projects').then(() => undefined, (e: CloudProjectsApiError) => e);
			results.push({ code: error?.code, status: error?.status, serverCode: error?.serverCode, kind: classifyCloudProjectsError(error), leaked: /Acme|secret/.test(error?.message ?? '') });
		}
		assert.deepStrictEqual(results, [
			{ code: 'not_authorized', status: 401, serverCode: 'bad_credentials', kind: CloudProjectErrorKind.NotAuthorized, leaked: false },
			{ code: 'not_authorized', status: 403, serverCode: 'forbidden', kind: CloudProjectErrorKind.NotAuthorized, leaked: false },
			{ code: 'person_token_required', status: 403, serverCode: 'person_token_required', kind: CloudProjectErrorKind.NotAuthorized, leaked: false },
		]);
	});

	test('the warning has the method, the path without query or identifiers, the status, the code and the request id, and nothing else', async () => {
		const logs: string[] = [];
		const client = createClient(() => new Response(JSON.stringify({ error: { code: 'bad_credentials', message: 'body for Acme project' } }), { status: 401, headers: { 'X-GitHub-Request-Id': 'ABCD:1234', 'Set-Cookie': 'session=hidden' } }), logs);
		await client.get('/projects/acme-project-42/sessions?cursor=abc&token=zzz').catch(() => undefined);
		assert.deepStrictEqual(logs, ['Cloud Projects request refused: GET projects/:id/sessions status=401 code=bad_credentials source=service requestId=ABCD:1234']);
		assert.ok(!logs.join('').includes(secretToken) && !/Acme|hidden|cursor|Bearer/.test(logs.join('')));
	});

	test('an unsafe code or request id is not logged', async () => {
		const logs: string[] = [];
		const client = createClient(() => new Response(JSON.stringify({ error: { code: 'has spaces and Acme', message: 'x' } }), { status: 403, headers: { 'X-Request-Id': 'a b' } }), logs);
		const error = await client.get('/projects').then(() => undefined, (e: CloudProjectsApiError) => e);
		assert.deepStrictEqual({ logs, serverCode: error?.serverCode, requestId: error?.requestId }, { logs: ['Cloud Projects request refused: GET projects status=403 code=none source=service'], serverCode: undefined, requestId: undefined });
	});

	test('the same refusal repeated is logged once, even with a new request id, until a request succeeds', async () => {
		const logs: string[] = [];
		let status = 401;
		let count = 0;
		const client = createClient(() => status === 200 ? new Response('{}') : new Response('{}', { status, headers: { 'X-Request-Id': `r${++count}` } }), logs);
		await client.get('/projects').catch(() => undefined);
		await client.get('/projects').catch(() => undefined);
		await client.get('/projects/a/sessions').catch(() => undefined);
		await client.get('/projects').catch(() => undefined);
		await client.get('/projects/a/sessions').catch(() => undefined);
		const loggedBeforeSuccess = logs.length;
		status = 200;
		await client.get('/projects');
		status = 401;
		await client.get('/projects').catch(() => undefined);
		assert.deepStrictEqual({ loggedBeforeSuccess, total: logs.length }, { loggedBeforeSuccess: 2, total: 3 });
	});

	test('the log line tells GitHub from the service, and keeps scope names and the SSO requirement without their values', async () => {
		const logs: string[] = [];
		const headers = { 'X-OAuth-Scopes': 'repo, read:org, BAD scope!', 'X-Accepted-OAuth-Scopes': 'admin:org', 'X-GitHub-SSO': 'required; url=https://github.com/orgs/x/sso?authorization_request=SECRET' };
		await createClient(() => new Response(JSON.stringify({ message: 'Resource protected by organization SAML enforcement' }), { status: 403, headers }), logs).get('/projects').catch(() => undefined);
		await createClient(() => new Response('plain', { status: 401 }), logs).get('/user').catch(() => undefined);
		assert.deepStrictEqual(logs, [
			'Cloud Projects request refused: GET projects status=403 code=none source=github scopes=repo,read:org acceptedScopes=admin:org sso=required',
			'Cloud Projects request refused: GET user status=401 code=none source=unknown',
		]);
	});

	test('path words of the service are kept and identifiers replaced', () => {
		assert.strictEqual(describeCloudProjectsPathForLog('/projects/p1/connectors/c1/system-agents/multiplayer/attachments?x=1'), 'projects/:id/connectors/:id/system-agents/multiplayer/attachments');
	});

	test('a refusal with no code of the service shows only the status', async () => {
		const error = await createClient(() => new Response('{}', { status: 403 }), []).get('/projects').then(() => undefined, (e: CloudProjectsApiError) => e);
		assert.deepStrictEqual(describeCloudProjectsRefusal({ status: error?.status, code: error?.serverCode }), { text: `This GitHub account or app isn't allowed to use Cloud Projects.`, detail: 'Status 403' });
	});

	test('other failures are not logged as refusals', async () => {
		const logs: string[] = [];
		await createClient(() => new Response('{}', { status: 500 }), logs).get('/projects').catch(() => undefined);
		assert.deepStrictEqual(logs, []);
	});

	test('a 401, a 403 and a missing person token read differently, each with status and code', () => {
		assert.deepStrictEqual([
			describeCloudProjectsRefusal({ status: 401, code: 'bad_credentials' }),
			describeCloudProjectsRefusal({ status: 403, code: 'forbidden' }),
			describeCloudProjectsRefusal({ status: 403, code: 'person_token_required' }),
			describeCloudProjectsRefusal({}),
		], [
			{ text: 'Your GitHub sign-in was not accepted. Sign in again, then retry.', detail: 'Status 401, code bad_credentials' },
			{ text: `This GitHub account or app isn't allowed to use Cloud Projects.`, detail: 'Status 403, code forbidden' },
			{ text: `This can't be done from VS Code with this sign-in yet. Use the web.`, detail: 'Status 403, code person_token_required' },
			{ text: `Your sign-in expired or your account isn't authorized for Cloud Projects.`, detail: undefined },
		]);
	});
});
