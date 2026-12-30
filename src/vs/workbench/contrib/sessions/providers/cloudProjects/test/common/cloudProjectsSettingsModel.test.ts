/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { ICloudProjectsStopOptions, ICloudProjectsVersionedWriteOptions } from '../../common/cloudProjectsDataClient.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { CLOUD_PROJECT_MEMORY_MAX_LENGTH, CloudProjectsAccountSettingsModel, CloudProjectSettingsModel } from '../../common/cloudProjectsSettingsModel.js';
import { ICloudProjectsWriteUi } from '../../common/cloudProjectsWriteRunner.js';

const projectId = 'project-aster';

/** Records the writes it receives and can be told to fail them. */
class RecordingDataClient extends CloudProjectsMockDataClient {
	readonly calls: string[] = [];
	readonly commandIds: (string | undefined)[] = [];
	readonly versions: (string | undefined)[] = [];
	readonly stopOptions: ICloudProjectsStopOptions[] = [];
	failures: Error[] = [];

	private _fail(call: string, options: { readonly commandId?: string; readonly version?: string } | undefined): void {
		this.calls.push(call);
		this.commandIds.push(options?.commandId);
		this.versions.push(options?.version);
		const failure = this.failures.shift();
		if (failure) {
			throw failure;
		}
	}

	override async setRepositoryAutonomy(project: string, repositoryId: string, autonomy: string, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		this._fail('autonomy', options);
		return super.setRepositoryAutonomy(project, repositoryId, autonomy);
	}

	override async setWorkerLimit(project: string, workerLimit: number, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		this._fail('workerLimit', options);
		return super.setWorkerLimit(project, workerLimit);
	}

	override async setMemory(project: string, memory: string, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		this._fail('memory', options);
		return super.setMemory(project, memory);
	}

	override async stopProject(project: string, options: ICloudProjectsStopOptions = {}): Promise<void> {
		this.stopOptions.push(options);
		this._fail('stop', options);
		return super.stopProject(project, options);
	}

	override async getProjectSettings() {
		return { ...await super.getProjectSettings(), version: 'v1' };
	}

	override async getAccountSettings() {
		return { ...await super.getAccountSettings(), version: 'a1' };
	}

	override async setAccountSettings(settings: Parameters<CloudProjectsMockDataClient['setAccountSettings']>[0], options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		this._fail('account', options);
		return super.setAccountSettings(settings);
	}
}

class TestUi implements ICloudProjectsWriteUi {
	readonly errors: string[] = [];
	retryAnswers: boolean[] = [];
	confirmations = 0;

	async confirmRetryAfterUnknownOutcome(): Promise<boolean> {
		this.confirmations++;
		return this.retryAnswers.shift() ?? false;
	}

	showError(message: string): void {
		this.errors.push(message);
	}
}

const unknownOutcome = () => new CloudProjectsApiError('network', 'network_error', undefined, true);

suite('Cloud Projects project settings', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	async function create(writable = true) {
		const data = new RecordingDataClient();
		const ui = new TestUi();
		const model = store.add(new CloudProjectSettingsModel({ projectId, writable }, data, ui));
		await model.load();
		return { data, ui, model };
	}

	test('reads the settings, falling back to the summary when a part cannot be read', async () => {
		const { model } = await create();
		assert.deepStrictEqual(model.state.kind === 'ready' && {
			workerLimit: model.state.data.workerLimit,
			memory: model.state.data.memory.memory,
			stopped: model.state.data.stopped,
			repositories: model.state.data.settings.repositories.map(r => r.autonomy),
		}, {
			workerLimit: { workerLimit: 3, maxWorkerLimit: 10 },
			memory: 'Prefer small, focused pull requests.',
			stopped: false,
			repositories: ['review', 'review'],
		});

		const data = new class extends CloudProjectsMockDataClient {
			override async getMemory(): Promise<never> { throw new Error('unavailable'); }
		}();
		const partial = store.add(new CloudProjectSettingsModel({ projectId, writable: true }, data, new TestUi()));
		await partial.load();
		assert.strictEqual(partial.state.kind === 'ready' && partial.state.data.memory.memory, 'Prefer small, focused pull requests.');
	});

	test('shows why nothing can be read', async () => {
		const data = new class extends CloudProjectsMockDataClient {
			override async getProjectSettings(): Promise<never> { throw new CloudProjectsApiError('no', 'forbidden', 403, false); }
		}();
		const model = store.add(new CloudProjectSettingsModel({ projectId, writable: true }, data, new TestUi()));
		await model.load();
		assert.deepStrictEqual(model.state, { kind: 'notAuthorized' });
	});

	test('does not write when read-only', async () => {
		const { data, model } = await create(false);
		const outcomes = [await model.setRepositoryAutonomy('981234', 'balanced'), await model.setWorkerLimit(2), await model.saveMemory('x'), await model.stop(), await model.resume()];
		assert.deepStrictEqual({ outcomes, calls: data.calls }, { outcomes: ['readOnly', 'readOnly', 'readOnly', 'readOnly', 'readOnly'], calls: [] });
	});

	test('a precondition failure is not resent and the settings are read again', async () => {
		const { data, ui, model } = await create();
		data.failures = [new CloudProjectsApiError('changed', 'precondition_failed', 412, false)];
		const outcome = await model.setRepositoryAutonomy('981234', 'autonomous');
		assert.deepStrictEqual({ outcome, calls: data.calls, versions: data.versions, confirmations: ui.confirmations, errors: ui.errors.length }, {
			outcome: 'conflict',
			calls: ['autonomy'],
			versions: ['v1'],
			confirmations: 0,
			errors: 1,
		});
	});

	test('an unknown outcome is retried with the identical command only when the user agrees', async () => {
		const { data, ui, model } = await create();
		data.failures = [unknownOutcome(), unknownOutcome()];
		ui.retryAnswers = [true];
		const first = await model.saveMemory('new memory');
		assert.deepStrictEqual({ first, calls: data.calls, sameCommand: new Set(data.commandIds).size === 1, confirmations: ui.confirmations }, {
			first: 'unknown',
			calls: ['memory', 'memory'],
			sameCommand: true,
			confirmations: 2,
		});
	});

	test('refuses an oversized memory and an invalid worker limit without sending them', async () => {
		const { data, model } = await create();
		const outcomes = [
			await model.saveMemory('x'.repeat(CLOUD_PROJECT_MEMORY_MAX_LENGTH + 1)),
			await model.setWorkerLimit(0),
			await model.setWorkerLimit(1.5),
			await model.setWorkerLimit(11),
		];
		assert.deepStrictEqual({ outcomes, calls: data.calls }, { outcomes: ['invalid', 'invalid', 'invalid', 'invalid'], calls: [] });
	});

	test('stopping cancels running turns and resends the same request until it completes', async () => {
		const { data, ui, model } = await create();
		data.failures = [new CloudProjectsApiError('incomplete', 'project_stop_incomplete', 503, false)];
		const first = await model.stop();
		const incomplete = model.state.kind === 'ready' && model.state.data.stopIncomplete;
		const second = await model.stop();
		assert.deepStrictEqual({
			first,
			incomplete,
			second,
			sameCommand: new Set(data.commandIds).size === 1,
			running: data.stopOptions.map(options => options.runningSessionIds),
			stopped: model.state.kind === 'ready' && [model.state.data.stopped, model.state.data.stopIncomplete],
			errors: ui.errors.length,
		}, {
			first: 'failed',
			incomplete: true,
			second: 'succeeded',
			sameCommand: true,
			running: [['session-review'], ['session-review']],
			stopped: [true, false],
			errors: 1,
		});

		assert.strictEqual(await model.resume(), 'succeeded');
		assert.strictEqual(model.state.kind === 'ready' && model.state.data.stopped, false);
	});

	test('sends the dedicated worker limit version with a limit change', async () => {
		const { data, model } = await create();
		assert.strictEqual(await model.setWorkerLimit(5), 'succeeded');
		assert.deepStrictEqual({ versions: data.versions, limit: model.state.kind === 'ready' && model.state.data.workerLimit.workerLimit }, { versions: ['v1'], limit: 5 });
	});
});

suite('Cloud Projects account settings', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	test('reads the defaults, the grant and the environments, and keeps unchanged fields when saving', async () => {
		const data = new RecordingDataClient();
		const model = store.add(new CloudProjectsAccountSettingsModel(true, data, new TestUi()));
		await model.load();
		const outcome = await model.update({ defaultModelId: 'model-fast' });
		assert.deepStrictEqual({
			outcome,
			versions: data.versions,
			state: model.state.kind === 'ready' && {
				settings: model.state.settings,
				grant: model.state.grant,
				environments: model.state.environments?.map(environment => environment.environmentId),
			},
		}, {
			outcome: 'succeeded',
			versions: ['a1'],
			state: {
				settings: { defaultModelId: 'model-fast', defaultEnvironmentId: 'environment-default', version: 'a1' },
				grant: { granted: true, scopes: ['repo'] },
				environments: ['environment-default'],
			},
		});
	});

	test('does not write when read-only', async () => {
		const data = new RecordingDataClient();
		const model = store.add(new CloudProjectsAccountSettingsModel(false, data, new TestUi()));
		await model.load();
		assert.deepStrictEqual({ outcome: await model.update({ defaultModelId: 'model-fast' }), calls: data.calls }, { outcome: 'readOnly', calls: [] });
	});
});
