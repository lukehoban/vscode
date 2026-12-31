/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { findCloudProjectElements } from './cloudProjectViewUtils.js';

const accessibleTexts = new WeakMap<HTMLElement, () => string>();

/**
 * Marks an element whose full text can be read in the accessible view; the text is read from the view's data when asked for.
 * The key names the item, so focus can return to the same item after the page redraws.
 */
export function setCloudProjectAccessibleText(element: HTMLElement, key: string, getText: () => string): void {
	accessibleTexts.set(element, getText);
	element.dataset.accessibleKey = key;
}

/** The closest marked element around `from` (itself included), with its text. */
export function findCloudProjectAccessibleText(from: Element | null): { readonly element: HTMLElement; readonly text: string } | undefined {
	for (let node: Element | null = from; node; node = node.parentElement) {
		if (dom.isHTMLElement(node)) {
			const getText = accessibleTexts.get(node);
			if (getText) {
				return { element: node, text: getText() };
			}
		}
	}
	return undefined;
}

const focusableSelector = (element: HTMLElement): boolean => element.tabIndex >= 0 && !(element as HTMLButtonElement).disabled;

/**
 * Where focus goes when the accessible view closes. The element it came from, or, when the page redrew meanwhile, the same item
 * in the page now (or what can take focus inside it). Undefined when the page has no such item.
 */
export function findCloudProjectFocusTarget(focused: HTMLElement, marked: HTMLElement, page: HTMLElement | undefined): HTMLElement | undefined {
	if (focused.isConnected) {
		return focused;
	}
	const key = marked.dataset.accessibleKey;
	if (!page || !key) {
		return undefined;
	}
	const item = findCloudProjectElements(page, element => element.dataset.accessibleKey === key)[0];
	if (!item) {
		return undefined;
	}
	return focusableSelector(item) ? item : findCloudProjectElements(item, focusableSelector)[0];
}
