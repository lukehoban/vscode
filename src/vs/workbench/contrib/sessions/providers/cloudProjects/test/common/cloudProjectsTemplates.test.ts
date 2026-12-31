/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiClient, describeCloudProjectsPathForLog, type CloudProjectsFetch } from '../../common/cloudProjectsApi.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { CloudProjectAutomationsMock } from '../../common/cloudProjectsAutomationsMock.js';
import {
	applyCloudProjectTemplate, CloudProjectTemplateApplyStatus, CloudProjectTemplateCommandIds, CloudProjectTemplatesClient, describeCloudProjectTemplateResults,
	ICloudProjectTemplate, ICloudProjectTemplateApplyRequest, ICloudProjectTemplatesProvider, parseCloudProjectTemplates,
} from '../../common/cloudProjectsTemplates.js';
import { ICloudProjectsWriteUi } from '../../common/cloudProjectsWriteRunner.js';

const template: ICloudProjectTemplate = { id: 'issue-triage', version: '1', title: 'Issue triage', description: '', adds: [] };
const repositories = [{ repositoryId: '1', fullName: 'octo/a' }, { repositoryId: '2', fullName: 'octo/b' }];

function createUi(retry = true): ICloudProjectsWriteUi & { readonly errors: string[]; retries: number } {
	const ui = {
		errors: [] as string[],
		retries: 0,
		confirmRetryAfterUnknownOutcome: async () => { ui.retries++; return retry; },
		showError: (message: string) => { ui.errors.push(message); },
	};
	return ui;
}

function createProvider(behaviour: (request: ICloudProjectTemplateApplyRequest, attempt: number) => void): ICloudProjectTemplatesProvider & { readonly requests: ICloudProjectTemplateApplyRequest[] } {
	const requests: ICloudProjectTemplateApplyRequest[] = [];
	return {
		requests,
		list: async () => [],
		apply: async (_projectId, _templateId, request) => {
			requests.push(request);
			behaviour(request, requests.filter(candidate => candidate.repository.repositoryId === request.repository.repositoryId).length);
		},
	};
}

suite('Cloud Projects templates', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('reads the templates leniently and leaves out those not meant for the catalog', () => {
		const templates = parseCloudProjectTemplates({
			kits: [
				{ id: 'a', version: 3, title: 'A', description: 'Does A', lanes: [{ title: 'Daily' }, 'Weekly', 7], parameters: { branch: {} }, surprise: { nested: true } },
				{ id: 'hidden', title: 'Hidden', catalog: false },
				{ title: 'No id' },
				null,
				{ id: 'bare' },
				{ id: 'a', title: 'Duplicate' },
			],
		});
		assert.deepStrictEqual(templates, [
			{ id: 'a', version: '3', title: 'A', description: 'Does A', adds: ['Daily', 'Weekly'] },
			{ id: 'bare', version: '', title: 'bare', description: '', adds: [] },
		]);
		assert.deepStrictEqual(parseCloudProjectTemplates('nonsense'), []);
	});

	test('applying posts the exact body to the template path, with no merge grant or autonomy unless chosen', async () => {
		const requests: { method: string; url: string; body: unknown }[] = [];
		const fetcher: CloudProjectsFetch = async (input, init) => {
			requests.push({ method: init?.method ?? 'GET', url: String(input).replace('https://api.github.com/takeoff/api/v1/', ''), body: JSON.parse(String(init?.body)) });
			return new Response('{}');
		};
		const client = new CloudProjectTemplatesClient(new CloudProjectsApiClient(async () => 'token', fetcher));
		await client.apply('p 1', 'issue-triage', { commandId: 'c1', repository: repositories[0], enable: false });
		await client.apply('p 1', 'issue-triage', { commandId: 'c2', repository: repositories[1], enable: true, autonomy: 'l2', mergeGrant: false });
		assert.deepStrictEqual(requests, [
			{ method: 'POST', url: 'projects/p%201/factory-kits/issue-triage/apply', body: { commandId: 'c1', repository: 'octo/a', enable: false } },
			{ method: 'POST', url: 'projects/p%201/factory-kits/issue-triage/apply', body: { commandId: 'c2', repository: 'octo/b', autonomy: 'l2', mergeGrant: false, enable: true } },
		]);
		assert.strictEqual(describeCloudProjectsPathForLog('projects/abc/factory-kits/issue-triage/apply'), 'projects/:id/factory-kits/:id/apply');
	});

	test('an already applied template is information, and the other repository is still applied', async () => {
		const provider = createProvider(request => {
			if (request.repository.repositoryId === '1') {
				throw new CloudProjectsApiError('already', 'kit_already_applied', 409, false);
			}
		});
		const ui = createUi();
		const results = await applyCloudProjectTemplate(provider, ui, 'p', template, repositories, { enable: false });
		assert.deepStrictEqual({ statuses: results.map(result => result.status), errors: ui.errors, needsAttention: describeCloudProjectTemplateResults(template, results).needsAttention }, {
			statuses: [CloudProjectTemplateApplyStatus.AlreadyApplied, CloudProjectTemplateApplyStatus.Applied], errors: [], needsAttention: false,
		});
	});

	test('an unknown outcome is sent again with the same command identifier, and a refusal is not', async () => {
		const provider = createProvider((request, attempt) => {
			if (request.repository.repositoryId === '1' && attempt === 1) {
				throw new CloudProjectsApiError('lost', 'http_503', 503, true);
			}
			if (request.repository.repositoryId === '2') {
				throw new CloudProjectsApiError('The repository is not connected.', 'project_repository_not_connected', 422, false);
			}
		});
		const ui = createUi();
		const results = await applyCloudProjectTemplate(provider, ui, 'p', template, repositories, { enable: true });
		const ids = provider.requests.map(request => `${request.repository.repositoryId}:${request.commandId}`);
		assert.deepStrictEqual({
			statuses: results.map(result => result.status),
			attempts: ids.length,
			sameIdentifier: ids[0] === ids[1],
			differentRepositories: ids[1] !== ids[2],
			retries: ui.retries,
			enable: provider.requests.map(request => request.enable),
		}, {
			statuses: [CloudProjectTemplateApplyStatus.Applied, CloudProjectTemplateApplyStatus.Failed],
			attempts: 3, sameIdentifier: true, differentRepositories: true, retries: 1, enable: [true, true, true],
		});
	});

	test('a result that stays unknown keeps its identifier for the next attempt', async () => {
		const provider = createProvider((_request, attempt) => {
			if (attempt === 1) {
				throw new CloudProjectsApiError('lost', 'http_503', 503, true);
			}
		});
		const commandIds = new Map<string, string>();
		const first = await applyCloudProjectTemplate(provider, createUi(false), 'p', template, [repositories[0]], { enable: false }, commandIds);
		const second = await applyCloudProjectTemplate(provider, createUi(), 'p', template, [repositories[0]], { enable: false }, commandIds);
		assert.deepStrictEqual({
			first: first.map(result => result.status), second: second.map(result => result.status),
			sameIdentifier: provider.requests[0].commandId === provider.requests[1].commandId, kept: commandIds.size,
		}, { first: [CloudProjectTemplateApplyStatus.Unknown], second: [CloudProjectTemplateApplyStatus.Applied], sameIdentifier: true, kept: 0 });
	});

	test('after A is applied and B is unknown, choosing only B sends B\'s same command identifier', async () => {
		const provider = createProvider((request, attempt) => {
			if (request.repository.repositoryId === '2' && attempt === 1) {
				throw new CloudProjectsApiError('lost', 'http_503', 503, true);
			}
		});
		const ids = new CloudProjectTemplateCommandIds();
		const first = await applyCloudProjectTemplate(provider, createUi(false), 'p', template, repositories, { enable: false }, ids.get(template, false));
		const second = await applyCloudProjectTemplate(provider, createUi(), 'p', template, [repositories[1]], { enable: false }, ids.get(template, false));
		const bRequests = provider.requests.filter(request => request.repository.repositoryId === '2');
		assert.deepStrictEqual({ first: first.map(result => result.status), second: second.map(result => result.status), sameIdentifier: bRequests[0].commandId === bRequests[1].commandId, requests: provider.requests.length }, {
			first: [CloudProjectTemplateApplyStatus.Applied, CloudProjectTemplateApplyStatus.Unknown], second: [CloudProjectTemplateApplyStatus.Applied], sameIdentifier: true, requests: 3,
		});
	});

	test('a sign-in that VS Code cannot give stops the remaining repositories and says so', async () => {
		const provider = createProvider(() => { throw new CloudProjectsApiError('This can\'t be done from VS Code yet. Use the web.', 'person_token_required', 403, false); });
		const results = await applyCloudProjectTemplate(provider, createUi(), 'p', template, repositories, { enable: false });
		const summary = describeCloudProjectTemplateResults(template, results);
		assert.deepStrictEqual({ statuses: results.map(result => result.status), requests: provider.requests.length, needsAttention: summary.needsAttention, mentionsWeb: summary.lines[1].includes('Use the web.') }, {
			statuses: [CloudProjectTemplateApplyStatus.NeedsWeb, CloudProjectTemplateApplyStatus.NotAttempted], requests: 1, needsAttention: true, mentionsWeb: true,
		});
	});

	test('the sample service lists the catalog only, adds an automation, and reports a second apply as already set up', async () => {
		const provider = new CloudProjectAutomationsMock();
		const listed = (await provider.templates!.list()).map(entry => entry.id);
		const results = await applyCloudProjectTemplate(provider.templates!, createUi(), 'p', template, [{ repositoryId: '981234', fullName: 'octo/a' }], { enable: false });
		const again = await applyCloudProjectTemplate(provider.templates!, createUi(), 'p', template, [{ repositoryId: '981234', fullName: 'octo/a' }], { enable: false });
		const automations = (await provider.listAutomations(['981234'])).automations.filter(automation => automation.name === 'Issue triage').map(automation => automation.enabled);
		assert.deepStrictEqual({ listed, first: results[0].status, again: again[0].status, automations }, {
			listed: ['issue-triage', 'dependency-care'], first: CloudProjectTemplateApplyStatus.Applied, again: CloudProjectTemplateApplyStatus.AlreadyApplied, automations: [false],
		});
	});
});
