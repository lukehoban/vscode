/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import * as dom from '../../../../../../base/browser/dom.js';
import { Codicon } from '../../../../../../base/common/codicons.js';
import { Emitter } from '../../../../../../base/common/event.js';
import { mock } from '../../../../../../base/test/common/mock.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../base/test/common/utils.js';
import { IQuickInputHideEvent, IQuickInputService, IQuickPick, IQuickPickItem, QuickInputHideReason, QuickPickInput } from '../../../../../../platform/quickinput/common/quickInput.js';
import { ICloudProject } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { cloudProjectIcon } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAppearance.js';
import { pickCloudProjectAppearanceChange, renderCloudProjectIcon } from '../../browser/cloudProjectIcons.js';

class TestQuickPick extends mock<IQuickPick<IQuickPickItem, { useSeparators: true }>>() {
	private readonly _onDidChangeValue = new Emitter<string>();
	private readonly _onDidAccept = new Emitter<{ inBackground: boolean }>();
	private readonly _onDidHide = new Emitter<IQuickInputHideEvent>();
	override readonly onDidChangeValue = this._onDidChangeValue.event;
	override readonly onDidAccept = this._onDidAccept.event;
	override readonly onDidHide = this._onDidHide.event;
	override value = '';
	override items: readonly QuickPickInput<IQuickPickItem>[] = [];
	override activeItems: readonly IQuickPickItem[] = [];
	override selectedItems: readonly IQuickPickItem[] = [];

	constructor(private readonly script: (picker: TestQuickPick) => void) { super(); }

	override show(): void { this.script(this); }
	override hide(): void { this._onDidHide.fire({ reason: QuickInputHideReason.Gesture }); }
	override dispose(): void {
		this._onDidChangeValue.dispose();
		this._onDidAccept.dispose();
		this._onDidHide.dispose();
	}

	search(value: string): void {
		this.value = value;
		this._onDidChangeValue.fire(value);
	}

	get labels(): string[] {
		return this.items.map(item => item.type === 'separator' ? `-- ${item.label}` : item.label ?? '');
	}

	choose(label: string): void {
		this.selectedItems = this.items.filter((item): item is IQuickPickItem => item.type !== 'separator' && item.label === label);
		this._onDidAccept.fire({ inBackground: false });
	}
}

suite('Cloud Projects icons', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	const project: ICloudProject = { projectId: 'p', name: 'P', icon: 'Bug', color: 'violet', createdAt: '', updatedAt: '', repositories: { mode: 'selected', repositories: [] } };

	function pickChange(field: 'icon' | 'color', script: (picker: TestQuickPick) => void, from = project) {
		const service = new class extends mock<IQuickInputService>() {
			override pick = (async (items: readonly IQuickPickItem[]) => items.find(item => item.id === field)) as unknown as IQuickInputService['pick'];
			override createQuickPick = (() => new TestQuickPick(script)) as unknown as IQuickInputService['createQuickPick'];
		};
		return pickCloudProjectAppearanceChange(service, from);
	}

	test('draws a hidden shape and replaces it when a row is reused', () => {
		const container = dom.$('.icon');
		const describe = () => ({ className: container.className, children: container.childElementCount, hidden: container.firstElementChild?.getAttribute('aria-hidden') ?? undefined, path: container.querySelector('svg > path')?.getAttribute('d') ?? undefined });
		const states = [];
		for (const icon of [cloudProjectIcon('Astroid'), cloudProjectIcon('Bug'), Codicon.inbox, cloudProjectIcon(undefined)]) {
			renderCloudProjectIcon(container, icon);
			states.push(describe());
		}
		const shape = (id: string) => ({ className: 'icon', children: 1, hidden: 'true', path: cloudProjectIcon(id).path });
		assert.deepStrictEqual(states, [shape('Astroid'), shape('Bug'), { className: 'icon codicon codicon-inbox', children: 0, hidden: undefined, path: undefined }, shape('Layers')]);
	});

	test('searches icons by group and saves the exact identifier', async () => {
		const seen: string[][] = [];
		let active: string[] = [];
		const change = await pickChange('icon', picker => {
			active = picker.activeItems.map(item => item.label);
			picker.search('wandsp');
			seen.push(picker.labels);
			picker.choose('Wand Sparkles');
		});
		assert.deepStrictEqual({ change, active, seen }, { change: { icon: 'WandSparkles' }, active: ['Bug'], seen: [['-- AI & science', 'Wand Sparkles']] });
	});

	test('resets a value that is chosen again and keeps it when cancelled', async () => {
		assert.deepStrictEqual([
			await pickChange('icon', picker => picker.choose('Bug')),
			await pickChange('color', picker => picker.choose('Purple')),
			await pickChange('color', picker => picker.choose('Gray')),
			// Nothing is set, so the default is a value like any other.
			await pickChange('icon', picker => picker.choose('Layers'), { ...project, icon: undefined }),
			await pickChange('icon', picker => picker.hide()),
		], [{ icon: null }, { color: null }, { color: 'neutral' }, { icon: 'Layers' }, undefined]);
	});
});
