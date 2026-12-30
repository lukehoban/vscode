/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiClient, type CloudProjectsFetch } from '../../common/cloudProjectsApi.js';
import { CloudProjectAutomationsClient, type ICloudProjectAutomationsProvider } from '../../common/cloudProjectsAutomationsClient.js';
import { CloudProjectAutomationsMock } from '../../common/cloudProjectsAutomationsMock.js';
import { CloudProjectAutomationsModel, canStopCloudProjectAutomationRun, validateCloudProjectAutomationInput, validateCloudProjectCron } from '../../common/cloudProjectsAutomationsModel.js';
import { isVisibleAutomationTag, parseCloudProjectAutomation } from '../../common/cloudProjectsAutomationsTypes.js';
import { CloudProjectsWriteStatus, type ICloudProjectsWriteUi } from '../../common/cloudProjectsWriteRunner.js';

class TestUi implements ICloudProjectsWriteUi {
	readonly errors: string[] = [];
	async confirmRetryAfterUnknownOutcome(): Promise<boolean> {
		return false;
	}
	showError(message: string): void {
		this.errors.push(message);
	}
}

interface IRequest { readonly method: string; readonly url: string; readonly body: unknown }

function json(body: unknown, status = 200): Response {
	return new Response(JSON.stringify(body), { status });
}

function createClient(respond: (request: IRequest) => Response) {
	const requests: IRequest[] = [];
	const fetcher: CloudProjectsFetch = async (input, init) => {
		const request = { method: init?.method ?? 'GET', url: String(input).replace('https://api.github.com/takeoff/api/v1/', ''), body: init?.body ? JSON.parse(String(init.body)) : undefined };
		requests.push(request);
		return respond(request);
	};
	return { client: new CloudProjectAutomationsClient(new CloudProjectsApiClient(async () => 'token', fetcher)), requests };
}

const rawAutomation = { id: 'a1', name: 'Weekly', repositoryId: 7, enabled: true, generation: 3, revisionId: 'rev', triggers: [], tags: ['project:x', 'ops'], activeRuns: { running: 0, queued: 0, complete: 0 } };

suite('Cloud Projects automations', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('validates cron expressions and the input', () => {
		assert.strictEqual(validateCloudProjectCron('0 9 * * 1'), undefined);
		assert.notStrictEqual(validateCloudProjectCron('not cron'), undefined);
		const errors = validateCloudProjectAutomationInput({ name: ' ', prompt: 'x', repositoryId: '1', enabled: true, triggers: [{ kind: 'schedule', cron: '0 9 * * 1' }, { kind: 'schedule', cron: 'bad' }] });
		assert.deepStrictEqual({ name: errors.name !== undefined, cron: errors.cron.map(e => e !== undefined), hasErrors: errors.hasErrors }, { name: true, cron: [false, true], hasErrors: true });
	});

	test('hides bookkeeping tags and tolerates malformed items', () => {
		assert.deepStrictEqual(parseCloudProjectAutomation(rawAutomation)?.tags, ['ops']);
		assert.strictEqual(isVisibleAutomationTag('project:abc'), false);
		assert.strictEqual(parseCloudProjectAutomation('nope'), undefined);
	});

	test('lists per repository, treats a refused repository as partial and pages runs to exhaustion', async () => {
		const { client, requests } = createClient(request => {
			if (request.url.startsWith('repositories/7/automations?')) {
				return json({ items: [rawAutomation], executionEnabled: false });
			}
			if (request.url.startsWith('repositories/8/automations?')) {
				return json({ error: { code: 'forbidden', message: 'No.' } }, 403);
			}
			if (request.url.includes('cursor=c1')) {
				return json({ items: [{ id: 'r2', definitionId: 'a1', state: 'running', origin: { kind: 'cron' } }], exhausted: true });
			}
			return json({ items: [], exhausted: false, nextCursor: 'c1' });
		});
		const list = await client.listAutomations(['7', '8']);
		assert.deepStrictEqual({ names: list.automations.map(a => a.name), partial: list.partial, executionEnabled: list.executionEnabled }, { names: ['Weekly'], partial: true, executionEnabled: false });
		const runs = await client.listRuns('7', 'a1');
		assert.deepStrictEqual({ ids: runs.runs.map(r => r.runId), exhausted: runs.exhausted, requests: requests.length }, { ids: ['r2'], exhausted: true, requests: 4 });
	});

	test('writes send the contract bodies', async () => {
		const { client, requests } = createClient(request => request.url.endsWith('/stop') ? json({ status: 'rejected', phase: 'settled' }) : json({}));
		const automation = parseCloudProjectAutomation(rawAutomation)!;
		await client.setEnabled(automation, false, 'cmd');
		await client.runNow(automation, 'req');
		const result = await client.stopRun(automation, { runId: 'run', automationId: 'a1', revisionId: 'rev', sessionId: 's', state: 'running', origin: 'cron', blocked: false }, 'stop-cmd');
		await client.dismissProposal({ proposalId: 'p', repositoryId: '7', automationId: '', state: 'pending', etag: '"e"', isNew: true }, 'no');
		assert.deepStrictEqual(requests.map(r => [r.method, r.url, r.body]), [
			['POST', 'repositories/7/automations/a1/enabled', { commandId: 'cmd', expectedGeneration: 3, enabled: false }],
			['POST', 'repositories/7/automations/a1/runs', { requestId: 'req', expectedRevisionId: 'rev', expectedGeneration: 3 }],
			['POST', 'repositories/7/automation-runs/run/stop', { commandId: 'stop-cmd', definitionId: 'a1', revisionId: 'rev', sessionId: 's' }],
			['POST', 'repositories/7/automation-proposals/p/dismiss', { etag: '"e"', reason: 'no' }],
		]);
		assert.strictEqual(result.status, 'rejected');
	});

	suite('model', () => {
		function createModel(provider: ICloudProjectAutomationsProvider = new CloudProjectAutomationsMock()) {
			const ui = new TestUi();
			const model = new CloudProjectAutomationsModel('p', () => ['981234'], provider, ui);
			return { model, ui, provider };
		}

		function ready(model: CloudProjectAutomationsModel) {
			const state = model.state;
			assert.strictEqual(state.kind, 'ready');
			return state as Extract<typeof state, { kind: 'ready' }>;
		}

		test('loads automations and proposals, and dismisses a proposal', async () => {
			const { model } = createModel();
			await model.refresh();
			const state = ready(model);
			assert.deepStrictEqual(state.proposals.map(p => p.proposalId), ['proposal-triage', 'proposal-weekly']);
			const result = await model.dismiss(state.proposals[0]);
			assert.strictEqual(result.status, CloudProjectsWriteStatus.Succeeded);
			assert.deepStrictEqual(ready(model).proposals.map(p => p.proposalId), ['proposal-weekly']);
			model.dispose();
		});

		test('enables, disables and runs an automation, and loads history', async () => {
			const { model } = createModel();
			await model.refresh();
			const automation = ready(model).automations[0];
			await model.setEnabled(automation, false);
			assert.strictEqual(ready(model).automations[0].enabled, false);
			assert.strictEqual((await model.run(ready(model).automations[0])).status, CloudProjectsWriteStatus.Succeeded);
			await model.loadHistory(ready(model).automations[0]);
			const history = model.getHistory(ready(model).automations[0]);
			assert.strictEqual(history?.kind, 'ready');
			model.dispose();
		});

		test('a stale generation refreshes instead of resending', async () => {
			const mock = new CloudProjectAutomationsMock();
			const { model } = createModel(mock);
			await model.refresh();
			const stale = ready(model).automations[0];
			await mock.setEnabled(stale, false);
			const result = await model.setEnabled(stale, true);
			assert.notStrictEqual(result.status, CloudProjectsWriteStatus.Succeeded);
			assert.strictEqual(ready(model).automations[0].enabled, false);
			model.dispose();
		});

		test('only active runs can be stopped, and authoring is mock only', async () => {
			assert.strictEqual(canStopCloudProjectAutomationRun({ runId: 'r', automationId: 'a', revisionId: 'v', state: 'running', origin: 'cron', blocked: false }), true);
			assert.strictEqual(canStopCloudProjectAutomationRun({ runId: 'r', automationId: 'a', revisionId: 'v', state: 'completed', outcome: 'completed', origin: 'cron', blocked: false }), false);
			const real = createModel(createClient(() => json({})).client);
			assert.strictEqual(real.model.canAuthor, false);
			const mock = createModel();
			assert.strictEqual(mock.model.canAuthor, true);
			real.model.dispose();
			mock.model.dispose();
		});
	});
});
