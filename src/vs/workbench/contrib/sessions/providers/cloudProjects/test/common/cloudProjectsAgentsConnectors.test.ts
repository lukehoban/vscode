/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectConnectorsModel, CloudProjectSystemAgentsModel } from '../../common/cloudProjectsAgentsConnectors.js';
import { getCloudProjectsConsentUrl, isCloudProjectsPersonTokenRequired, parseCloudProjectConnectors, parseCloudProjectSystemAgents } from '../../common/cloudProjectsAgentsConnectorsModels.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { ICloudProjectsWriteUi } from '../../common/cloudProjectsWriteRunner.js';

class RecordingClient extends CloudProjectsMockDataClient {
	readonly saves: unknown[] = [];
	failure: Error | undefined;

	override async saveSystemAgent(project: string, role: string, change: { readonly prompt: string } | { readonly enabled: boolean }, options: { readonly revisionId: string }): Promise<void> {
		this.saves.push({ role, change, revisionId: options.revisionId });
		if (this.failure) {
			throw this.failure;
		}
		return super.saveSystemAgent(project, role, change, options);
	}
}

suite('Cloud Projects agents and connectors', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	const ui: ICloudProjectsWriteUi = { confirmRetryAfterUnknownOutcome: async () => false, showError: () => { } };

	test('parsing is lenient and never invents a status', () => {
		assert.deepStrictEqual(parseCloudProjectConnectors({ connectors: [{ name: 'a' }, { nope: 1 }] }), [{ name: 'a', displayName: undefined, description: undefined, connected: undefined, status: undefined }]);
		assert.deepStrictEqual(parseCloudProjectSystemAgents('junk').agents, []);
		assert.strictEqual(parseCloudProjectSystemAgents([{ role: 'x' }]).agents[0].enabled, undefined);
	});

	test('the consent address must be https', () => {
		assert.deepStrictEqual(
			['https://example.com/a', 'http://example.com/a', 'javascript:alert(1)', 'https://user:pw@example.com/', undefined].map(getCloudProjectsConsentUrl),
			['https://example.com/a', undefined, undefined, undefined, undefined]);
	});

	test('person_token_required is recognised', () => {
		assert.strictEqual(isCloudProjectsPersonTokenRequired(new CloudProjectsApiError('x', 'person_token_required', 403, false)), true);
		assert.strictEqual(isCloudProjectsPersonTokenRequired(new CloudProjectsApiError('x', 'forbidden', 403, false)), false);
	});

	test('the prompt limit counts bytes and a draft over it is not sent', async () => {
		const client = new RecordingClient();
		const model = new CloudProjectSystemAgentsModel('p', true, client, ui);
		await model.load();
		assert.strictEqual(await model.savePrompt('reviewer', '€'.repeat(8001)), 'invalid');
		assert.deepStrictEqual(client.saves, []);
		assert.strictEqual(await model.savePrompt('reviewer', 'New'), 'succeeded');
		assert.deepStrictEqual(client.saves, [{ role: 'reviewer', change: { prompt: 'New' }, revisionId: 'a1' }]);
		model.dispose();
	});

	test('a conflict re-reads and does not resend', async () => {
		const client = new RecordingClient();
		const model = new CloudProjectSystemAgentsModel('p', true, client, ui);
		await model.load();
		client.failure = new CloudProjectsApiError('x', 'revision_conflict', 409, false);
		assert.strictEqual(await model.setEnabled('reviewer', false), 'conflict');
		assert.strictEqual(client.saves.length, 1);
		model.dispose();
	});

	test('a conflict after our own change was applied counts as success', async () => {
		const client = new RecordingClient();
		const model = new CloudProjectSystemAgentsModel('p', true, client, ui);
		await model.load();
		const original = client.saveSystemAgent.bind(client);
		client.saveSystemAgent = async (project, role, change, options) => {
			await original(project, role, change, options);
			throw new CloudProjectsApiError('lost', 'network_error', 0, true);
		};
		assert.strictEqual(await model.setEnabled('reviewer', false), 'succeeded');
		assert.strictEqual(client.saves.length, 1);
		model.dispose();
	});

	test('read-only models refuse writes', async () => {
		const client = new RecordingClient();
		const model = new CloudProjectSystemAgentsModel('p', false, client, ui);
		await model.load();
		assert.strictEqual(await model.setEnabled('reviewer', false), 'readOnly');
		assert.deepStrictEqual(client.saves, []);
		model.dispose();
	});

	test('connect keeps a https consent address; disconnect updates the list', async () => {
		const model = new CloudProjectConnectorsModel(new CloudProjectsMockDataClient(), ui, true);
		await model.load();
		assert.strictEqual(await model.connect('chat'), 'succeeded');
		assert.strictEqual(model.getConsentUrl('chat'), 'https://example.com/consent/chat');
		assert.strictEqual(await model.disconnect('tracker'), 'succeeded');
		const state = model.state;
		assert.deepStrictEqual(state.kind === 'ready' ? state.data.map(c => c.connected) : [], [true, false]);
		model.dispose();
	});

	test('a refusal that needs the person keeps the section readable', async () => {
		const client = new RecordingClient();
		const model = new CloudProjectSystemAgentsModel('p', true, client, ui);
		await model.load();
		client.failure = new CloudProjectsApiError('x', 'person_token_required', 403, false);
		await model.setEnabled('reviewer', false);
		assert.strictEqual(model.blocked, true);
		assert.strictEqual(model.state.kind, 'ready');
		assert.strictEqual(await model.setEnabled('reviewer', true), 'readOnly');
		assert.strictEqual(client.saves.length, 1);
		model.dispose();
	});
});
