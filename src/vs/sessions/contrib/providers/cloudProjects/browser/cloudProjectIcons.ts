/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectIcons.css';
import * as dom from '../../../../../base/browser/dom.js';
import { asCSSUrl, CssFragment } from '../../../../../base/browser/cssValue.js';
import { createStyleSheet } from '../../../../../base/browser/domStylesheets.js';
import { Codicon } from '../../../../../base/common/codicons.js';
import { DisposableStore } from '../../../../../base/common/lifecycle.js';
import Severity from '../../../../../base/common/severity.js';
import { ThemeIcon } from '../../../../../base/common/themables.js';
import { hasKey } from '../../../../../base/common/types.js';
import { URI } from '../../../../../base/common/uri.js';
import { localize } from '../../../../../nls.js';
import { IQuickInputService, IQuickPickItem, QuickPickInput } from '../../../../../platform/quickinput/common/quickInput.js';
import { themeColorFromId } from '../../../../../platform/theme/common/themeService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { cloudProjectColors, cloudProjectIcon, cloudProjectIconGroups, ICloudProjectIcon, searchCloudProjectIcons } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAppearance.js';
import { ICloudProjectAppearance } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsManagement.js';

const strokeAttributes = { 'viewBox': '0 0 24 24', 'fill': 'none', 'stroke-width': '2', 'stroke-linecap': 'round', 'stroke-linejoin': 'round' };

/** Shows a codicon or the shape of a project in an `.icon` element, which may have shown another one before. */
export function renderCloudProjectIcon(container: HTMLElement, icon: ThemeIcon | ICloudProjectIcon): void {
	// `ThemeIcon.isThemeIcon` accepts anything with an identifier, which shapes have too.
	if (!hasKey(icon, { path: true })) {
		dom.clearNode(container);
		container.className = `icon ${ThemeIcon.asClassName(icon)}`;
		return;
	}
	container.className = 'icon';
	// The name of the project is read already, so the icon is only decoration.
	dom.reset(container, dom.$.SVG('svg', { ...strokeAttributes, 'width': '16', 'height': '16', 'stroke': 'currentColor', 'aria-hidden': 'true', 'focusable': 'false' }, dom.$.SVG('path', { d: icon.path })));
}

const pickerIconClass = 'cloud-project-picker-icon';

/** A quick pick item only takes a class for its icon, so each shape becomes a mask that takes the color of the row. */
function createPickerIconRules(): string {
	const attributes = Object.entries({ ...strokeAttributes, 'stroke': '#000' }).map(([name, value]) => `${name}="${value}"`).join(' ');
	return cloudProjectIconGroups.flatMap(group => group.icons).map(icon => {
		const image: CssFragment = asCSSUrl(URI.from({ scheme: 'data', path: `image/svg+xml,<svg xmlns="http://www.w3.org/2000/svg" ${attributes}><path d="${icon.path}"/></svg>` }));
		return `.${pickerIconClass}-${icon.id} { mask-image: ${image}; }`;
	}).join('\n');
}

interface IValueItem extends IQuickPickItem {
	readonly value: string;
}

const currentDescription = localize('cloudProjects.appearance.current', "Current, select again to reset");

/** Lets the user choose a value. Resolves to `null` when the current one is chosen again, which resets it, and to `undefined` when cancelled. */
function pickValue(quickInputService: IQuickInputService, options: { readonly title: string; readonly placeholder: string; readonly noResults: string; readonly current: string | undefined; readonly getItems: (query: string) => QuickPickInput<IValueItem>[] }): Promise<string | null | undefined> {
	return new Promise(resolve => {
		const store = new DisposableStore();
		const picker = store.add(quickInputService.createQuickPick<IValueItem>({ useSeparators: true }));
		picker.title = options.title;
		picker.placeholder = options.placeholder;
		// The items are searched here, because a match on the title of a group shows the whole group.
		picker.matchOnLabel = false;
		picker.sortByLabel = false;
		const update = () => {
			const items = options.getItems(picker.value);
			picker.items = items;
			picker.severity = items.length ? Severity.Ignore : Severity.Info;
			picker.validationMessage = items.length ? undefined : options.noResults;
		};
		update();
		const current = picker.items.find((item): item is IValueItem => item.type !== 'separator' && item.value === options.current);
		if (current) {
			picker.activeItems = [current];
		}
		store.add(picker.onDidChangeValue(update));
		store.add(picker.onDidAccept(() => {
			const item = picker.selectedItems.at(0);
			if (item) {
				resolve(item.value === options.current ? null : item.value);
				picker.hide();
			}
		}));
		store.add(picker.onDidHide(() => {
			resolve(undefined);
			store.dispose();
		}));
		picker.show();
	});
}

async function pickIcon(quickInputService: IQuickInputService, current: string | undefined): Promise<string | null | undefined> {
	const store = new DisposableStore();
	createStyleSheet(undefined, style => style.textContent = createPickerIconRules(), store);
	try {
		return await pickValue(quickInputService, {
			title: localize('cloudProjects.appearance.icon', "Select an Icon"),
			placeholder: localize('cloudProjects.appearance.icon.search', "Search icons by name or group"),
			noResults: localize('cloudProjects.appearance.icon.none', "No matching icons"),
			current,
			getItems: query => searchCloudProjectIcons(query).flatMap<QuickPickInput<IValueItem>>(group => [
				{ type: 'separator', label: group.title },
				...group.icons.map(icon => ({
					value: icon.id,
					label: icon.label,
					description: icon.id === current ? currentDescription : undefined,
					iconClass: `${pickerIconClass} ${pickerIconClass}-${icon.id}`,
				})),
			]),
		});
	} finally {
		store.dispose();
	}
}

function pickColor(quickInputService: IQuickInputService, current: string | undefined): Promise<string | null | undefined> {
	return pickValue(quickInputService, {
		title: localize('cloudProjects.appearance.color', "Select a Color"),
		placeholder: localize('cloudProjects.appearance.color.search', "Search colors by name"),
		noResults: localize('cloudProjects.appearance.color.none', "No matching colors"),
		current,
		getItems: query => cloudProjectColors
			.filter(color => color.label.toLowerCase().includes(query.trim().toLowerCase()))
			.map(color => ({
				value: color.id,
				label: color.label,
				description: color.id === current ? currentDescription : undefined,
				iconClass: ThemeIcon.asClassName(Codicon.circleFilled),
				iconColor: themeColorFromId(color.color),
			})),
	});
}

/**
 * Asks for a new icon or a new color. Only one of them changes at a time, because choosing the current value resets it.
 * Resolves to the change, or to `undefined` when cancelled.
 */
export async function pickCloudProjectAppearanceChange(quickInputService: IQuickInputService, project: ICloudProject): Promise<Partial<ICloudProjectAppearance> | undefined> {
	const defaultLabel = localize('cloudProjects.appearance.default', "Default");
	const icon = cloudProjectIcon(project.icon);
	const choice = await quickInputService.pick<IQuickPickItem & { readonly id: 'icon' | 'color' }>([
		{ id: 'icon', label: localize('cloudProjects.appearance.changeIcon', "Change Icon…"), description: icon.id === project.icon ? icon.label : defaultLabel },
		{ id: 'color', label: localize('cloudProjects.appearance.changeColor', "Change Color…"), description: cloudProjectColors.find(color => color.id === project.color)?.label ?? (project.color?.startsWith('#') ? project.color : defaultLabel) },
	], { title: localize('cloudProjects.appearance.title', "Change Icon and Color") });
	if (!choice) {
		return undefined;
	}
	if (choice.id === 'icon') {
		const value = await pickIcon(quickInputService, project.icon);
		return value === undefined ? undefined : { icon: value };
	}
	const value = await pickColor(quickInputService, project.color);
	return value === undefined ? undefined : { color: value };
}
