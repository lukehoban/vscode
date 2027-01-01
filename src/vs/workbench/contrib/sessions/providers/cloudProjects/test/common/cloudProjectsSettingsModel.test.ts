/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { ICloudProjectsAccountWriteOptions, ICloudProjectsAutonomyChange, ICloudProjectsStopOptions, ICloudProjectsVersionedWriteOptions } from '../../common/cloudProjectsDataClient.js';
import { describeCustomCloudProjectAutonomy, getCloudProjectPairedFactoryAutonomy, getCloudProjectResponsibilities, isCustomCloudProjectAutonomy } from '../../common/cloudProjectsAutonomy.js';
import { ICloudProjectSessionSummary } from '../../common/cloudProjectsDataModels.js';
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
	readonly cancelled: string[] = [];
	readonly order: string[] = [];
	listing: { workers: ICloudProjectSessionSummary[]; complete: boolean } | undefined;
	failCancelFor: string | undefined;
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

	override async listProjectWorkers(scope: Parameters<CloudProjectsMockDataClient['listProjectWorkers']>[0]) {
		return this.listing ?? super.listProjectWorkers(scope);
	}

	override async cancelSession(sessionId: string, options?: Parameters<CloudProjectsMockDataClient['cancelSession']>[1]) {
		this.cancelled.push(sessionId);
		this.order.push(`cancel:${sessionId}`);
		if (sessionId === this.failCancelFor) {
			throw new Error('unreadable');
		}
		return super.cancelSession(sessionId, options);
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
		this.order.push('stop');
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
			memory: model.state.data.memory?.memory,
			stopped: model.state.data.stopped,
			repositories: model.state.data.settings.repositories?.map(r => r.autonomy),
		}, {
			workerLimit: { workerLimit: 3, defaultLimit: 3, effectiveLimit: 3, source: 'project', version: 'w1' },
			memory: 'Prefer small, focused pull requests.',
			stopped: false,
			repositories: ['L2', 'L3'],
		});

		const data = new class extends CloudProjectsMockDataClient {
			override async getMemory(): Promise<never> { throw new Error('unavailable'); }
		}();
		const partial = store.add(new CloudProjectSettingsModel({ projectId, writable: true }, data, new TestUi()));
		await partial.load();
		assert.strictEqual(partial.state.kind === 'ready' && partial.state.data.memory, undefined);
	});

	test('a failed memory or session limit read is its own state and nothing is written', async () => {
		const data = new class extends RecordingDataClient {
			override async getMemory(): Promise<never> { throw new Error('unavailable'); }
			override async getWorkerLimit(): Promise<never> { throw new Error('unavailable'); }
		}();
		const model = store.add(new CloudProjectSettingsModel({ projectId, writable: true }, data, new TestUi()));
		await model.load();
		const outcomes = [await model.saveMemory('overwrite'), await model.setWorkerLimit(2)];
		assert.deepStrictEqual({
			flags: model.state.kind === 'ready' && [model.state.data.memoryReadFailed, model.state.data.workerLimitReadFailed],
			outcomes,
			calls: data.calls,
		}, { flags: [true, true], outcomes: ['readOnly', 'readOnly'], calls: [] });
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
		const outcome = await model.setRepositoryAutonomy('981234', { autonomy: 'L1' });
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
		];
		assert.deepStrictEqual({ outcomes, calls: data.calls }, { outcomes: ['invalid', 'invalid', 'invalid'], calls: [] });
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
			running: data.cancelled,
			stopped: model.state.kind === 'ready' && [model.state.data.stopped, model.state.data.stopIncomplete],
			errors: ui.errors.length,
		}, {
			first: 'failed',
			incomplete: true,
			second: 'succeeded',
			sameCommand: true,
			running: ['session-review', 'session-tests', 'session-review', 'session-tests'],
			stopped: [true, false],
			errors: 1,
		});

		assert.strictEqual(await model.resume(), 'succeeded');
		assert.strictEqual(model.state.kind === 'ready' && model.state.data.stopped, false);
	});

	test('stops first and then cancels; a refusal cancels nothing; an unknown outcome or incomplete stop still cancels', async () => {
		const data = new RecordingDataClient();
		const model = store.add(new CloudProjectSettingsModel({ projectId, writable: true, coordinatorSessionId: 'coordinator' }, data, new TestUi()));
		await model.load();
		data.listing = { complete: true, workers: [{ sessionId: 'w1' }] };
		const incomplete = () => model.state.kind === 'ready' && model.state.data.stopIncomplete;
		const run = async (failure: Error | undefined) => {
			data.order.length = 0;
			data.failures = failure ? [failure] : [];
			const outcome = await model.stop();
			return { outcome, order: [...data.order], incomplete: incomplete() };
		};
		assert.deepStrictEqual({
			ordered: await run(undefined),
			refused: await run(new CloudProjectsApiError('no', 'project_stop_conflict', 409, false)),
			unknown: await run(unknownOutcome()),
			stopIncomplete: await run(new CloudProjectsApiError('incomplete', 'project_stop_incomplete', 503, false)),
		}, {
			ordered: { outcome: 'succeeded', order: ['stop', 'cancel:coordinator', 'cancel:w1'], incomplete: false },
			refused: { outcome: 'conflict', order: ['stop'], incomplete: false },
			unknown: { outcome: 'unknown', order: ['stop', 'cancel:coordinator', 'cancel:w1'], incomplete: true },
			stopIncomplete: { outcome: 'failed', order: ['stop', 'cancel:coordinator', 'cancel:w1'], incomplete: true },
		});
	});

	test('stopping also cancels the coordinator and workers that do not report an active turn, and warns when sessions were not checked', async () => {
		const data = new RecordingDataClient();
		const model = store.add(new CloudProjectSettingsModel({ projectId, writable: true, coordinatorSessionId: 'coordinator' }, data, new TestUi()));
		await model.load();
		data.listing = { complete: true, workers: [{ sessionId: 'running-worker', status: 'running' }, { sessionId: 'archived-worker', archived: true }] };
		await model.stop();
		const clean = model.state.kind === 'ready' && model.state.data.stopUnchecked;
		const cancelledClean = [...data.cancelled];

		data.cancelled.length = 0;
		data.listing = { complete: false, workers: [{ sessionId: 'w1' }] };
		await model.stop();
		const partial = model.state.kind === 'ready' && [model.state.data.stopUnchecked, model.state.data.stopped];

		data.listing = { complete: true, workers: [{ sessionId: 'w1' }] };
		data.failCancelFor = 'w1';
		await model.stop();
		const unreadable = model.state.kind === 'ready' && model.state.data.stopUnchecked;
		assert.deepStrictEqual({ cancelledClean, clean, partial, unreadable }, { cancelledClean: ['coordinator', 'running-worker'], clean: false, partial: [true, true], unreadable: true });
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

	test('choosing a level sends its paired automation value, and the pair is Custom when it matches no level', async () => {
		const { data, model } = await create();
		await model.setLevel('L5');
		await model.setFactoryLevel('tune');
		assert.deepStrictEqual({
			bodies: data.bodies,
			pairs: ['L1', 'L4', 'L5'].map(getCloudProjectPairedFactoryAutonomy),
			custom: [isCustomCloudProjectAutonomy('L5', 'self_manage'), isCustomCloudProjectAutonomy('L5', 'tune')],
		}, {
			bodies: [{ autonomy: 'L5', factoryAutonomy: 'self_manage' }, { autonomy: 'L5', factoryAutonomy: 'tune' }],
			pairs: ['propose', 'propose', 'self_manage'],
			custom: [false, true],
		});
	});

	test('a custom pair is described with the level and automation names, never their codes', () => {
		assert.deepStrictEqual(describeCustomCloudProjectAutonomy('L3', 'self_manage'), 'Custom: Supervised level, Self-manage for automation changes');
	});

	test('who does what follows the effective level and automation value', () => {
		const texts = (level: string, factory: string | undefined, includeAutomations: boolean) => getCloudProjectResponsibilities(level, factory, includeAutomations).map(row => row.value);
		assert.deepStrictEqual({
			l2: texts('L2', undefined, true),
			l4: texts('L4', undefined, true),
			tune: texts('L3', 'tune', true),
			separateMenu: texts('L5', 'self_manage', false),
		}, {
			l2: ['You merge', 'You answer', 'Your approval'],
			l4: ['Sessions merge', 'Sessions answer', 'Sessions change'],
			tune: ['Sessions merge', 'You answer', 'Edit existing, propose new'],
			separateMenu: ['Sessions merge', 'Sessions answer'],
		});
	});

	test('a repository is not set above the level of the project', async () => {
		const { data, model } = await create();
		const outcome = await model.setRepositoryAutonomy('981234', { autonomy: 'L5' });
		assert.deepStrictEqual({ outcome, calls: data.calls }, { outcome: 'invalid', calls: [] });
	});

	test('does not write a saved value whose etag is missing or malformed', async () => {
		const data = new class extends RecordingDataClient {
			override async getWorkerLimit() {
				return { workerLimit: 3, version: 'bad\netag' };
			}
		}();
		const model = store.add(new CloudProjectSettingsModel({ projectId, writable: true }, data, new TestUi()));
		await model.load();
		assert.deepStrictEqual({ outcome: await model.setWorkerLimit(4), calls: data.calls }, { outcome: 'readOnly', calls: [] });
	});

	test('memory that is not found twice is not offered, and the running count is read', async () => {
		let attempts = 0;
		const data = new class extends RecordingDataClient {
			override async getMemory(): Promise<never> {
				attempts++;
				throw new CloudProjectsApiError('none', 'not_found', 404, false);
			}
		}();
		const model = store.add(new CloudProjectSettingsModel({ projectId, writable: true }, data, new TestUi()));
		await model.load();
		assert.deepStrictEqual(model.state.kind === 'ready' && { attempts, memory: model.state.data.memory, running: model.state.data.running?.partial }, { attempts: 2, memory: undefined, running: false });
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
			bodies: [{ dailyWorkerCap: 30, needsYouCap: 5, autonomy: 'L3', expectedETag: 'account-1' }],
			settings: { status: 'ready', autonomy: 'L3', dailyWorkerCap: 30, needsYouCap: 5, etag: 'account-2' },
			grant: { state: 'authenticated', granted: true, scopes: ['repo'] },
		});
	});

	test('keeps the stored daily cap and autonomy when only the other cap changes', async () => {
		const { data, model } = await create();
		await model.update({ needsYouCap: 7 });
		assert.deepStrictEqual(data.bodies, [{ needsYouCap: 7, dailyWorkerCap: 20, autonomy: 'L3', expectedETag: 'account-1' }]);
	});

	test('is read-only until incomplete defaults are reloaded, and never writes', async () => {
		const data = new class extends RecordingDataClient {
			override async getAccountSettings() {
				return { status: 'incomplete' as const, needsYouCap: 1, etag: undefined };
			}
		}();
		const model = store.add(new CloudProjectsAccountSettingsModel(true, data, new TestUi()));
		await model.load();
		const outcome = await model.update({ dailyWorkerCap: 2, needsYouCap: 3 });
		assert.deepStrictEqual({ status: model.state.kind === 'ready' && model.state.settings.status, outcome, calls: data.calls }, { status: 'incomplete', outcome: 'readOnly', calls: [] });
	});

	test('keeps enabled environments of hidden kinds in a save, and leaves them out after a refusal', async () => {
		const data = new class extends RecordingDataClient {
			override async listEnvironments() {
				return {
					generation: 1, environments: [
						{ environmentId: 'a', name: 'A', enabled: true, kind: 'user-local' },
						{ environmentId: 'hidden', name: 'H', enabled: true, kind: 'org-runner' },
					]
				};
			}
		}();
		const model = store.add(new CloudProjectsAccountSettingsModel(true, data, new TestUi()));
		await model.load();
		data.failures = [new CloudProjectsApiError('no', 'environment_not_eligible', 422, false)];
		await model.setEnabledEnvironments(['a']);
		const refused = model.ineligibleRefused;
		await model.setEnabledEnvironments(['a']);
		assert.deepStrictEqual({ refused, bodies: data.bodies }, { refused: true, bodies: [{ ids: ['a', 'hidden'], expectedGeneration: 1 }, { ids: ['a'], expectedGeneration: 1 }] });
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
