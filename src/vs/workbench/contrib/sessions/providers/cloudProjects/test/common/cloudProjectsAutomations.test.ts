/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiClient, type CloudProjectsFetch } from '../../common/cloudProjectsApi.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { CloudProjectAutomationsModel, getCloudProjectProposalChanges, validateCloudProjectAutomationInput, validateCloudProjectCron } from '../../common/cloudProjectsAutomationsModel.js';
import { CloudProjectsDataClient, type ICloudProjectsDataProvider } from '../../common/cloudProjectsDataClient.js';
import { parseCloudProjectAutomationDetails, parseCloudProjectAutomationRun } from '../../common/cloudProjectsDataModels.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { CloudProjectsWriteStatus, type ICloudProjectsWriteUi } from '../../common/cloudProjectsWriteRunner.js';

class TestUi implements ICloudProjectsWriteUi {
	readonly errors: string[] = [];
	retries = 0;
	retry = true;
	async confirmRetryAfterUnknownOutcome(): Promise<boolean> {
		this.retries++;
		return this.retry;
	}
	showError(message: string): void {
		this.errors.push(message);
	}
}

suite('Cloud Projects automations', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	function readyState(model: CloudProjectAutomationsModel) {
		const state = model.state;
		assert.strictEqual(state.kind, 'ready');
		return state as Extract<typeof state, { kind: 'ready' }>;
	}

	function createModel(provider: ICloudProjectsDataProvider = new CloudProjectsMockDataClient(), ui = new TestUi()) {
		let next = 0;
		const model = new CloudProjectAutomationsModel('p', provider, ui, () => `request-${++next}`);
		return { model, ui, provider };
	}

	test('validates cron expressions and the input', () => {
		assert.strictEqual(validateCloudProjectCron('0 9 * * 1'), undefined);
		assert.notStrictEqual(validateCloudProjectCron('not cron'), undefined);
		assert.notStrictEqual(validateCloudProjectCron('  '), undefined);
		const errors = validateCloudProjectAutomationInput({ name: ' ', prompt: 'x', triggers: [{ kind: 'schedule', cron: '0 9 * * 1' }, { kind: 'schedule', cron: 'bad' }, { kind: 'event', event: 'push' }] });
		assert.deepStrictEqual({ name: errors.name !== undefined, prompt: errors.prompt, cron: errors.cron.map(e => e !== undefined), hasErrors: errors.hasErrors }, { name: true, prompt: undefined, cron: [false, true], hasErrors: true });
	});

	test('parses triggers in every shape the service may use, and runs', () => {
		const base = { id: 'a', name: 'A', prompt: 'p', enabled: true };
		assert.deepStrictEqual(parseCloudProjectAutomationDetails({ ...base, triggers: [{ type: 'schedule', cron: '0 9 * * 1' }, { type: 'event', event: 'push' }] })?.triggers, [{ kind: 'schedule', cron: '0 9 * * 1' }, { kind: 'event', event: 'push' }]);
		assert.deepStrictEqual(parseCloudProjectAutomationDetails({ ...base, schedule: '0 8 * * *' })?.triggers, [{ kind: 'schedule', cron: '0 8 * * *' }]);
		assert.strictEqual(parseCloudProjectAutomationRun({ id: 'r', status: 'failed', sessionId: 's' })?.status, 'failed');
		assert.strictEqual(parseCloudProjectAutomationRun('nope'), undefined);
	});

	test('derives the changes of a proposal when the service gives none', () => {
		const changes = getCloudProjectProposalChanges(
			{ proposalId: 'x', name: 'New', kind: 'update', automationId: 'a', triggers: [], prompt: 'p', changes: [], requiresPerson: false },
			[{ automationId: 'a', name: 'Old', enabled: true, prompt: 'p', triggers: [], repositoryIds: [] }]);
		assert.deepStrictEqual(changes, [{ field: 'name', before: 'Old', after: 'New' }]);
	});

	test('refresh reports loading, ready and failures', async () => {
		const { model } = createModel();
		assert.strictEqual(model.state.kind, 'loading');
		await model.refresh();
		assert.strictEqual(model.state.kind, 'ready');
		model.dispose();

		const denied = createModel(Object.assign(Object.create(new CloudProjectsMockDataClient()), { listAutomationDetails: async () => { throw new CloudProjectsApiError('no', 'not_authorized', 403, false); } }));
		await denied.model.refresh();
		assert.strictEqual(denied.model.state.kind, 'notAuthorized');
		denied.model.dispose();

		const mock = new CloudProjectsMockDataClient();
		const broken = createModel(Object.assign(Object.create(mock), { listAutomationDetails: async () => { throw new Error('boom'); } }));
		await broken.model.refresh();
		assert.deepStrictEqual(broken.model.state, { kind: 'error', message: 'boom' });
		broken.model.dispose();
	});

	test('a failing proposal list leaves the automations usable', async () => {
		const mock = new CloudProjectsMockDataClient();
		const { model } = createModel(Object.assign(Object.create(mock), { listAutomationProposals: async () => { throw new Error('x'); } }));
		await model.refresh();
		assert.ok(model.state.kind === 'ready' && model.state.proposalsUnavailable && model.state.automations.length === 1);
		model.dispose();
	});

	test('creates, disables, runs with history, and deletes', async () => {
		const { model } = createModel();
		await model.refresh();
		const created = await model.save({ name: 'Nightly', prompt: 'Do it', triggers: [{ kind: 'schedule', cron: '0 1 * * *' }], repositoryIds: [] });
		assert.strictEqual(created.status, CloudProjectsWriteStatus.Succeeded);
		const automation = readyState(model).automations.find(candidate => candidate.name === 'Nightly')!;

		await model.setEnabled(automation, false);
		assert.ok(model.state.kind === 'ready' && model.state.automations.find(candidate => candidate.name === 'Nightly')!.enabled === false);

		await model.run(automation);
		const runs = model.getRuns(automation.automationId);
		assert.ok(runs?.kind === 'ready' && runs.runs.length === 1 && runs.runs[0].status === 'running');

		await model.delete(automation);
		assert.ok(model.state.kind === 'ready' && !model.state.automations.some(candidate => candidate.name === 'Nightly'));
		model.dispose();
	});

	test('run sends the same request id again after an unknown outcome', async () => {
		const mock = new CloudProjectsMockDataClient();
		const ids: (string | undefined)[] = [];
		const provider: ICloudProjectsDataProvider = Object.assign(Object.create(mock), {
			runAutomation: async (projectId: string, automationId: string, options?: { requestId?: string }) => {
				ids.push(options?.requestId);
				if (ids.length === 1) {
					throw new CloudProjectsApiError('lost', 'network', undefined, true);
				}
				return mock.runAutomation(projectId, automationId, options);
			},
		});
		const { model, ui } = createModel(provider);
		await model.refresh();
		const result = await model.run(readyState(model).automations[0]);
		assert.deepStrictEqual({ status: result.status, ids, retries: ui.retries }, { status: CloudProjectsWriteStatus.Succeeded, ids: ['request-1', 'request-1'], retries: 1 });
		model.dispose();
	});

	test('a refused proposal stays and explains itself', async () => {
		const mock = new CloudProjectsMockDataClient();
		const provider: ICloudProjectsDataProvider = Object.assign(Object.create(mock), {
			resolveAutomationProposal: async () => { throw new CloudProjectsApiError('forbidden', 'forbidden', 403, false); },
		});
		const { model, ui } = createModel(provider);
		await model.refresh();
		const proposal = readyState(model).proposals[0];
		const result = await model.resolveProposal(proposal, true);
		assert.strictEqual(result.status, CloudProjectsWriteStatus.Failed);
		assert.strictEqual(ui.errors.length, 1);
		assert.ok(model.state.kind === 'ready' && model.state.proposals.length === 2);
		model.dispose();
	});

	test('a second write on the same automation is ignored while one is in flight', async () => {
		const mock = new CloudProjectsMockDataClient();
		let release!: () => void;
		const gate = new Promise<void>(resolve => release = resolve);
		let calls = 0;
		const provider: ICloudProjectsDataProvider = Object.assign(Object.create(mock), {
			setAutomationEnabled: async () => { calls++; await gate; },
		});
		const { model } = createModel(provider);
		await model.refresh();
		const automation = readyState(model).automations[0];
		const first = model.setEnabled(automation, false);
		const second = await model.setEnabled(automation, false);
		release();
		await first;
		assert.deepStrictEqual({ calls, second: second.status }, { calls: 1, second: CloudProjectsWriteStatus.Failed });
		model.dispose();
	});

	test('the client deletes with a version and lists runs', async () => {
		const requests: { method: string; url: string; headers: unknown; body: unknown }[] = [];
		const fetcher: CloudProjectsFetch = async (input, init) => {
			requests.push({ method: init?.method ?? 'GET', url: String(input), headers: init?.headers, body: init?.body ? JSON.parse(String(init.body)) : undefined });
			return new Response(JSON.stringify({ runs: [{ id: 'r1', status: 'succeeded' }] }), { status: 200 });
		};
		const client = new CloudProjectsDataClient(new CloudProjectsApiClient(async () => 'token', fetcher), { delay: async () => { }, createCommandId: () => 'command-1', createRequestId: () => 'request-1' });
		const runs = await client.listAutomationRuns('p', 'a');
		await client.deleteAutomation('p', 'a', { version: '3' });
		assert.deepStrictEqual({ runs: runs.map(run => run.runId), methods: requests.map(request => request.method), deleteBody: requests[1].body }, { runs: ['r1'], methods: ['GET', 'DELETE'], deleteBody: { commandId: 'command-1' } });
	});
});
