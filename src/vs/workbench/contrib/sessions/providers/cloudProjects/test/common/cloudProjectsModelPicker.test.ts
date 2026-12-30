/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProjectModelConfig, ICloudProjectModelSelection } from '../../common/cloudProjectsChat.js';
import { CloudProjectsMockChatBackend } from '../../common/cloudProjectsChatMock.js';
import { buildCloudProjectModelPicker, ICloudProjectModelPickerInput } from '../../common/cloudProjectsModelPicker.js';

suite('Cloud Projects model picker', () => {

	ensureNoDisposablesAreLeakedInTestSuite();

	const selection: ICloudProjectModelSelection = {
		current: { id: 'sample-model', name: 'Sample Model' },
		choices: [
			{ id: 'auto', name: 'Auto' },
			{ id: 'sample-model', name: 'Sample Model' },
			{ id: 'off', name: 'Off', policyState: 'disabled' },
			{ id: 'new', name: 'New', policyState: 'unconfigured' },
			{ id: 'reason', name: 'Reason', unavailableReason: 'Not on this plan.' },
		],
	};
	const config: ICloudProjectModelConfig = {
		current: { reasoningEffort: 'high' },
		options: [{ modelIds: ['sample-model'], reasoningEffort: { values: ['low', 'high'], labels: { low: 'Low', high: 'High' }, default: 'low' } }],
	};
	const input: ICloudProjectModelPickerInput = { selection, config, sessionStatus: 'idle', writable: true };

	function summarize(groups: ReturnType<typeof buildCloudProjectModelPicker>) {
		return groups?.groups.map(group => ({ id: group.id, items: group.items.map(item => `${item.id}${item.locked ? ':locked' : ''}`) }));
	}

	test('lists only allowed models, shows the current model and effort', () => {
		const picker = buildCloudProjectModelPicker(input);
		assert.deepStrictEqual({ groups: summarize(picker), values: [...picker!.values], reason: picker!.disabledReason }, {
			groups: [{ id: 'model', items: ['auto', 'sample-model'] }, { id: 'reasoningEffort', items: ['low', 'high'] }],
			values: [['model', 'sample-model'], ['reasoningEffort', 'high']],
			reason: undefined,
		});
	});

	test('keeps a current model that can no longer be chosen, locked', () => {
		const picker = buildCloudProjectModelPicker({ ...input, selection: { ...selection, current: { id: 'off', name: 'Off' } }, config: undefined });
		assert.deepStrictEqual(summarize(picker), [{ id: 'model', items: ['auto', 'sample-model', 'off:locked'] }]);
		assert.strictEqual(buildCloudProjectModelPicker({ ...input, selection: { current: { id: 'gone', name: 'Gone' }, choices: [] }, config: undefined })?.groups[0].items[0].locked, true);
	});

	test('is disabled with a reason when read-only, not changeable now, or the service gives a reason', () => {
		const reasons = [
			buildCloudProjectModelPicker({ ...input, writable: false })?.disabledReason,
			buildCloudProjectModelPicker({ ...input, sessionStatus: 'failed' })?.disabledReason,
			buildCloudProjectModelPicker({ ...input, selection: { ...selection, unavailableReason: 'Managed by your organization.' } })?.disabledReason,
		];
		assert.ok(reasons.every(reason => !!reason));
		assert.strictEqual(reasons[2], 'Managed by your organization.');
		const disabled = buildCloudProjectModelPicker({ ...input, writable: false })!;
		assert.ok(disabled.groups.every(group => group.items.every(item => item.locked) && group.description === disabled.disabledReason));
		assert.deepStrictEqual([...disabled.values], [['model', 'sample-model'], ['reasoningEffort', 'high']]);
	});

	test('has no picker when the service reported no models, so sending is unaffected', () => {
		assert.strictEqual(buildCloudProjectModelPicker({ ...input, selection: undefined }), undefined);
		assert.strictEqual(buildCloudProjectModelPicker({ ...input, selection: { choices: [] } }), undefined);
	});

	test('falls back to the default effort and omits the group for models without one', () => {
		assert.strictEqual(buildCloudProjectModelPicker({ ...input, config: { ...config, current: {} } })?.values.get('reasoningEffort'), 'low');
		assert.strictEqual(buildCloudProjectModelPicker({ ...input, selection: { ...selection, current: { id: 'auto', name: 'Auto' } } })?.groups.length, 1);
	});

	test('sample data offers a picker', async () => {
		const snapshot = await new CloudProjectsMockChatBackend().getSnapshot('session-coordinator');
		const picker = buildCloudProjectModelPicker({ selection: snapshot?.modelSelection, config: snapshot?.modelConfig, sessionStatus: snapshot?.session.status, writable: true });
		assert.deepStrictEqual(summarize(picker), [{ id: 'model', items: ['auto', 'sample-model'] }]);
	});
});
