/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { ICloudProjectsAccountWriteOptions, ICloudProjectsAutonomyChange, ICloudProjectsStopOptions, ICloudProjectsVersionedWriteOptions } from '../../common/cloudProjectsDataClient.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { CLOUD_PROJECT_MEMORY_DEFAULT_MAX_BYTES, CloudProjectsAccountSettingsModel, getCloudProjectsUtf8ByteLength, CloudProjectSettingsModel } from '../../common/cloudProjectsSettingsModel.js';
import { ICloudProjectsWriteUi } from '../../common/cloudProjectsWriteRunner.js';

const projectId = 'project-aster';

/** Records the writes it receives and can be told to fail them. */
class RecordingDataClient extends CloudProjectsMockDataClient {
	readonly calls: string[] = [];
	readonly commandIds: (string | undefined)[] = [];
	readonly versions: (string | undefined)[] = [];
	readonly bodies: unknown[] = [];
	readonly stopOptions: ICloudProjectsStopOptions[] = [];
	failures: Error[] = [];

	private _fail(call: string, body: unknown, options: { readonly commandId?: string; readonly version?: string } | undefined): void {
		this.calls.push(call);
		this.commandIds.push(options?.commandId);
		this.versions.push(options?.version);
		this.bodies.push(body);
		const failure = this.failures.shift();
		if (failure) {
			throw failure;
		}
	}

	override async setProjectAutonomy(project: string, change: Parameters<CloudProjectsMockDataClient['setProjectAutonomy']>[1], options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		this._fail('projectAutonomy', change, options);
		return super.setProjectAutonomy(project, change);
	}

	override async setRepositoryAutonomy(project: string, repositoryId: string, change: ICloudProjectsAutonomyChange, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		this._fail('autonomy', change, options);
		return super.setRepositoryAutonomy(project, repositoryId, change);
	}

	override async setWorkerLimit(project: string, workerLimit: number | null, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		this._fail('workerLimit', workerLimit, options);
		return super.setWorkerLimit(project, workerLimit);
	}

	override async setMemory(project: string, memory: string, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		this._fail('memory', memory, options);
		return super.setMemory(project, memory);
	}

	override async stopProject(project: string, options: ICloudProjectsStopOptions = {}): Promise<void> {
		this.stopOptions.push(options);
		this._fail('stop', undefined, options);
		return super.stopProject(project, options);
	}

	override async getProjectSettings() {
		const settings = await super.getProjectSettings();
		return { ...settings, version: 'v1', repositories: settings.repositories?.map(repository => ({ ...repository, etag: `r-${repository.repositoryId}` })) };
	}

	override async getWorkerLimit() {
		return { ...await super.getWorkerLimit(), version: 'w1' };
	}

	override async getMemory() {
		return { ...await super.getMemory(), version: 'm1' };
	}

	override async setAccountSettings(settings: Parameters<CloudProjectsMockDataClient['setAccountSettings']>[0], options?: ICloudProjectsAccountWriteOptions): Promise<void> {
		this._fail('account', { ...settings, expectedETag: options?.expectedETag }, { commandId: options?.commandId });
		return super.setAccountSettings(settings);
	}

	override async setEnabledEnvironments(ids: readonly string[], expectedGeneration: number): Promise<void> {
		this._fail('environments', { ids, expectedGeneration }, undefined);
		return super.setEnabledEnvironments(ids, expectedGeneration);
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
			repositories: model.state.data.settings.repositories?.map(r => r.autonomy),
		}, {
			workerLimit: { workerLimit: 3, maxWorkerLimit: 10, version: 'w1' },
			memory: 'Prefer small, focused pull requests.',
			stopped: false,
			repositories: ['L2', 'L3'],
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
		const outcomes = [await model.setRepositoryAutonomy('981234', { autonomy: 'L3' }), await model.setWorkerLimit(2), await model.saveMemory('x'), await model.stop(), await model.resume()];
		assert.deepStrictEqual({ outcomes, calls: data.calls }, { outcomes: ['readOnly', 'readOnly', 'readOnly', 'readOnly', 'readOnly'], calls: [] });
	});

	test('a precondition failure is not resent and the settings are read again', async () => {
		const { data, ui, model } = await create();
		data.failures = [new CloudProjectsApiError('changed', 'precondition_failed', 412, false)];
		const outcome = await model.setRepositoryAutonomy('981234', { autonomy: 'L5' });
		assert.deepStrictEqual({ outcome, calls: data.calls, versions: data.versions, confirmations: ui.confirmations, errors: ui.errors.length }, {
			outcome: 'conflict',
			calls: ['autonomy'],
			versions: ['r-981234'],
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
			await model.saveMemory('x'.repeat(CLOUD_PROJECT_MEMORY_DEFAULT_MAX_BYTES + 1)),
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
		assert.deepStrictEqual({ versions: data.versions, limit: model.state.kind === 'ready' && model.state.data.workerLimit.workerLimit }, { versions: ['w1'], limit: 5 });
	});
});

suite('Cloud Projects project settings contract', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	async function create() {
		const data = new RecordingDataClient();
		const ui = new TestUi();
		const model = store.add(new CloudProjectSettingsModel({ projectId, writable: true }, data, ui));
		await model.load();
		return { data, ui, model };
	}

	test('the memory limit counts UTF-8 bytes, not characters', async () => {
		const { data, model } = await create();
		const fits = '€'.repeat(2730); // 8190 bytes in 2730 characters
		const tooBig = '€'.repeat(2731); // 8193 bytes in 2731 characters
		assert.deepStrictEqual({
			bytes: [getCloudProjectsUtf8ByteLength(fits), getCloudProjectsUtf8ByteLength(tooBig), getCloudProjectsUtf8ByteLength('a€😀')],
			fits: model.validateMemory(fits),
			tooBig: model.validateMemory(tooBig) !== undefined,
			outcome: await model.saveMemory(tooBig),
			calls: data.calls,
		}, { bytes: [8190, 8193, 8], fits: undefined, tooBig: true, outcome: 'invalid', calls: [] });
	});

	test('a resend keeps the command, the body and the If-Match version', async () => {
		const { data, ui, model } = await create();
		data.failures = [unknownOutcome()];
		ui.retryAnswers = [true];
		const outcome = await model.saveMemory('notes');
		assert.deepStrictEqual({ outcome, calls: data.calls, commands: new Set(data.commandIds).size, versions: data.versions, bodies: data.bodies }, {
			outcome: 'succeeded',
			calls: ['memory', 'memory'],
			commands: 1,
			versions: ['m1', 'm1'],
			bodies: ['notes', 'notes'],
		});
	});

	test('a precondition failure on the memory keeps the edit state to the caller and does not resend', async () => {
		const { data, model } = await create();
		data.failures = [new CloudProjectsApiError('changed', 'precondition_failed', 412, false)];
		assert.deepStrictEqual({ outcome: await model.saveMemory('mine'), calls: data.calls }, { outcome: 'conflict', calls: ['memory'] });
	});

	test('clearing a memory that has content asks first', async () => {
		const { data, model } = await create();
		const declined = await model.saveMemory('', async () => false);
		const accepted = await model.saveMemory('', async () => true);
		assert.deepStrictEqual({ declined, accepted, calls: data.calls, bodies: data.bodies }, { declined: 'cancelled', accepted: 'succeeded', calls: ['memory'], bodies: [''] });
	});

	test('the project autonomy sends the level and the settings version, and an empty worker limit clears it', async () => {
		const { data, model } = await create();
		await model.setProjectAutonomy({ autonomy: 'L4', factoryAutonomy: 'tune' });
		await model.setWorkerLimit(null);
		assert.deepStrictEqual({ calls: data.calls, versions: data.versions, bodies: data.bodies }, {
			calls: ['projectAutonomy', 'workerLimit'],
			versions: ['v1', 'w1'],
			bodies: [{ autonomy: 'L4', factoryAutonomy: 'tune' }, null],
		});
	});

	test('the repository control is unavailable when the service does not list repositories', async () => {
		const data = new class extends RecordingDataClient {
			override async getProjectSettings() {
				return { ...await super.getProjectSettings(), repositories: undefined };
			}
		}();
		const model = store.add(new CloudProjectSettingsModel({ projectId, writable: true }, data, new TestUi()));
		await model.load();
		assert.deepStrictEqual({ outcome: await model.setRepositoryAutonomy('981234', { autonomy: 'L1' }), calls: data.calls }, { outcome: 'readOnly', calls: [] });
	});

	test('a conflicting stop is read again rather than resent', async () => {
		const { data, model } = await create();
		data.failures = [new CloudProjectsApiError('conflict', 'project_stop_conflict', 409, false)];
		assert.deepStrictEqual({ outcome: await model.stop(), calls: data.calls }, { outcome: 'conflict', calls: ['stop'] });
	});
});

suite('Cloud Projects account settings', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	async function create(writable = true) {
		const data = new RecordingDataClient();
		const ui = new TestUi();
		const model = store.add(new CloudProjectsAccountSettingsModel(writable, data, ui));
		await model.load();
		return { data, ui, model };
	}

	test('saves both caps with the etag that was read in the body', async () => {
		const { data, model } = await create();
		const outcome = await model.update({ dailyWorkerCap: 30, needsYouCap: 5 });
		assert.deepStrictEqual({
			outcome,
			bodies: data.bodies,
			settings: model.state.kind === 'ready' && model.state.settings,
			grant: model.state.kind === 'ready' && model.state.grant,
		}, {
			outcome: 'succeeded',
			bodies: [{ dailyWorkerCap: 30, needsYouCap: 5, expectedETag: 'account-1' }],
			settings: { dailyWorkerCap: 30, needsYouCap: 5, etag: 'account-2' },
			grant: { granted: true, scopes: ['repo'] },
		});
	});

	test('sends an empty expectedETag when there is none', async () => {
		const data = new class extends RecordingDataClient {
			override async getAccountSettings() {
				return { dailyWorkerCap: 1, needsYouCap: 1 };
			}
		}();
		const model = store.add(new CloudProjectsAccountSettingsModel(true, data, new TestUi()));
		await model.load();
		await model.update({ dailyWorkerCap: 2, needsYouCap: 3 });
		assert.deepStrictEqual(data.bodies, [{ dailyWorkerCap: 2, needsYouCap: 3, expectedETag: '' }]);
	});

	test('a stale account is read again and not resent', async () => {
		const { data, model } = await create();
		data.failures = [new CloudProjectsApiError('stale', 'conflict', 409, false)];
		assert.deepStrictEqual({ outcome: await model.update({ dailyWorkerCap: 30, needsYouCap: 5 }), calls: data.calls }, { outcome: 'conflict', calls: ['account'] });
	});

	test('refuses caps outside their ranges', async () => {
		const { data, model } = await create();
		const outcomes = [
			await model.update({ dailyWorkerCap: 1001, needsYouCap: 5 }),
			await model.update({ dailyWorkerCap: -1, needsYouCap: 5 }),
			await model.update({ dailyWorkerCap: 0, needsYouCap: 0 }),
			await model.update({ dailyWorkerCap: 0, needsYouCap: 51 }),
		];
		assert.deepStrictEqual({ outcomes, calls: data.calls }, { outcomes: ['invalid', 'invalid', 'invalid', 'invalid'], calls: [] });
	});

	test('enables environments against the generation that was read, with at most 20', async () => {
		const { data, model } = await create();
		const tooMany = await model.setEnabledEnvironments(Array.from({ length: 21 }, (_, i) => `e${i}`));
		const outcome = await model.setEnabledEnvironments(['environment-default']);
		assert.deepStrictEqual({ tooMany, outcome, bodies: data.bodies, commandIds: data.commandIds }, {
			tooMany: 'invalid',
			outcome: 'succeeded',
			bodies: [{ ids: ['environment-default'], expectedGeneration: 1 }],
			commandIds: [undefined],
		});
	});

	test('does not write when read-only', async () => {
		const { data, model } = await create(false);
		assert.deepStrictEqual({ outcome: await model.update({ dailyWorkerCap: 1, needsYouCap: 1 }), calls: data.calls }, { outcome: 'readOnly', calls: [] });
	});
});
