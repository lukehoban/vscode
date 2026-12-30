/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { parseCloudProjectConnectors } from '../../common/cloudProjectsAgentsConnectorsModels.js';
import { parseCloudProject } from '../../common/cloudProjects.js';
import { ICloudProjectsAutonomyChange, ICloudProjectsVersionedWriteOptions } from '../../common/cloudProjectsDataClient.js';
import { parseCloudProjectSettings, parseCloudProjectsModels } from '../../common/cloudProjectsDataModels.js';
import { CloudProjectsMockDataClient } from '../../common/cloudProjectsMockDataClient.js';
import { CloudProjectSettingsModel } from '../../common/cloudProjectsSettingsModel.js';
import { ICloudProjectsWriteUi } from '../../common/cloudProjectsWriteRunner.js';

const ui: ICloudProjectsWriteUi = { confirmRetryAfterUnknownOutcome: async () => false, showError: () => { } };

class VersionRecordingClient extends CloudProjectsMockDataClient {
	readonly versions: (string | undefined)[] = [];
	override async setProjectAutonomy(projectId: string, change: ICloudProjectsAutonomyChange, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		this.versions.push(options?.version);
		return super.setProjectAutonomy(projectId, change);
	}
	override async setRepositoryAutonomy(projectId: string, repositoryId: string, change: ICloudProjectsAutonomyChange, options?: ICloudProjectsVersionedWriteOptions): Promise<void> {
		this.versions.push(options?.version);
		return super.setRepositoryAutonomy(projectId, repositoryId, change);
	}
}

suite('Cloud Projects settings in the shape the service sends', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	test('reads project values and the etag nested under project, and still accepts the flat shape', () => {
		const nested = parseCloudProjectSettings({ project: { autonomy: 'L2', factoryAutonomy: 'tune', etag: 'p1', effective: { autonomy: 'L2', factoryAutonomy: 'tune' } } });
		const flat = parseCloudProjectSettings({ autonomy: 'L4', factoryAutonomy: 'propose', etag: 'p2', effectiveAutonomy: 'L4' });
		assert.deepStrictEqual(
			[nested, flat].map(settings => [settings.autonomy, settings.factoryAutonomy, settings.effectiveAutonomy, settings.version]),
			[['L2', 'tune', 'L2', 'p1'], ['L4', 'propose', 'L4', 'p2']]);
	});

	test('a repository override is read from override, not shown as following the project', () => {
		const settings = parseCloudProjectSettings({
			project: { autonomy: 'L3', etag: 'p1' },
			repositories: [
				{ repositoryId: '1', override: { autonomy: 'L1', factoryAutonomy: 'propose' }, effective: { autonomy: 'L1', factoryAutonomy: 'propose' }, etag: 'r1' },
				{ repositoryId: '2', override: null, effective: { autonomy: 'L3' }, etag: 'r2' },
				{ repositoryId: '3', autonomy: 'L2', effectiveAutonomy: 'L2', etag: 'r3' },
			],
		});
		assert.deepStrictEqual(settings.repositories?.map(r => [r.repositoryId, r.autonomy, r.factoryAutonomy, r.effectiveAutonomy, r.etag]), [
			['1', 'L1', 'propose', 'L1', 'r1'],
			['2', undefined, undefined, 'L3', 'r2'],
			['3', 'L2', undefined, 'L2', 'r3'],
		]);
	});

	test('the mock answers in the nested shape and each write sends the etag of what it changes', async () => {
		const data = new VersionRecordingClient();
		const model = store.add(new CloudProjectSettingsModel({ projectId: 'project-aster', writable: true }, data, ui));
		await model.load();
		await model.setProjectAutonomy({ autonomy: 'L4', factoryAutonomy: 'tune' });
		await model.setRepositoryAutonomy('981234', { autonomy: 'L1' });
		assert.deepStrictEqual(data.versions, ['project-1', 'repository-981234-2']);
	});

	test('a saved value without a usable etag is never written', async () => {
		const noEtag = new class extends VersionRecordingClient {
			override async getProjectSettings() {
				return parseCloudProjectSettings({ project: { autonomy: 'L2' }, repositories: [{ repositoryId: '1', override: { autonomy: 'L1' } }] });
			}
		}();
		const badEtag = new class extends VersionRecordingClient {
			override async getProjectSettings() {
				return parseCloudProjectSettings({ project: { autonomy: 'L2', etag: 'bad\netag' }, repositories: [{ repositoryId: '1', override: { autonomy: 'L1' }, etag: 'r\n1' }] });
			}
		}();
		const outcomes: string[] = [];
		for (const data of [noEtag, badEtag]) {
			const model = store.add(new CloudProjectSettingsModel({ projectId: 'project-aster', writable: true }, data, ui));
			await model.load();
			outcomes.push(await model.setProjectAutonomy({ autonomy: 'L3' }), await model.setRepositoryAutonomy('1', { autonomy: 'L1' }));
			assert.deepStrictEqual(data.versions, []);
		}
		assert.deepStrictEqual(outcomes, ['readOnly', 'readOnly', 'readOnly', 'readOnly']);
	});

	test('defaults that were never overridden are written without an etag, and an unusable etag is still refused', async () => {
		const project = { stopped: false };
		const cases: [string, unknown, string | undefined][] = [
			['empty etags', { ...project, project: { effective: { autonomy: 'L3', factoryAutonomy: 'propose' }, etag: '' }, repositories: [{ repositoryId: '1', override: null, effective: { autonomy: 'L3', factoryAutonomy: 'propose' }, etag: '' }] }, 'written'],
			['absent etags', { ...project, project: { effective: { autonomy: 'L3' } }, repositories: [{ repositoryId: '1', override: null, effective: { autonomy: 'L3' } }] }, 'written'],
			['invalid etags', { ...project, project: { effective: { autonomy: 'L3' }, etag: 'bad\netag' }, repositories: [{ repositoryId: '1', override: null, effective: { autonomy: 'L3' }, etag: 'bad\netag' }] }, 'refused'],
		];
		const results: unknown[] = [];
		for (const [name, raw, expected] of cases) {
			const data = new class extends VersionRecordingClient {
				override async getProjectSettings() {
					return parseCloudProjectSettings(raw);
				}
			}();
			const model = store.add(new CloudProjectSettingsModel({ projectId: 'project-aster', writable: true }, data, ui));
			await model.load();
			const outcomes = [await model.setProjectAutonomy({ autonomy: 'L2' }), await model.setRepositoryAutonomy('1', { autonomy: 'L1' })];
			results.push([name, outcomes, data.versions, expected]);
		}
		assert.deepStrictEqual(results, [
			['empty etags', ['succeeded', 'succeeded'], [undefined, undefined], 'written'],
			['absent etags', ['succeeded', 'succeeded'], [undefined, undefined], 'written'],
			['invalid etags', ['readOnly', 'readOnly'], [], 'refused'],
		]);
	});

	test('the mock sends an empty etag for a repository without an override', async () => {
		const data = new CloudProjectsMockDataClient();
		await data.setRepositoryAutonomy('project-aster', '981234', { autonomy: null });
		const settings = await data.getProjectSettings();
		assert.deepStrictEqual(settings.repositories?.map(r => [r.repositoryId, r.autonomy, r.etag]), [['981234', undefined, ''], ['981235', 'L3', 'repository-981235-2']]);
	});

	test('connectors decide connected from status, and never from an unknown one', () => {
		const connectors = parseCloudProjectConnectors({ connectors: [{ name: 'a', status: 'connected' }, { name: 'b', status: 'not_connected' }, { name: 'c', status: 'expired' }, { name: 'd', connected: false, status: 'connected' }] });
		assert.deepStrictEqual(connectors.map(c => c.connected), [true, false, undefined, false]);
	});

	test('models keep reasoning efforts, category and preview', () => {
		assert.deepStrictEqual(parseCloudProjectsModels({ models: [{ id: 'm1', name: 'M', reasoningEfforts: ['low', 4, 'high'], category: 'powerful', preview: true }, { id: 'm2' }] }), [
			{ modelId: 'm1', name: 'M', reasoningEfforts: ['low', 'high'], category: 'powerful', preview: true },
			{ modelId: 'm2', name: 'm2', reasoningEfforts: [], category: undefined, preview: undefined },
		]);
	});

	test('a project without status or orchestrator is read, with lastLookedAt ignored', () => {
		const project = parseCloudProject({ projectId: 'p', name: 'N', createdAt: 'a', updatedAt: 'b', lastLookedAt: 'c' });
		assert.deepStrictEqual([project?.projectId, project?.status, project?.orchestrator], ['p', undefined, undefined]);
	});
});
