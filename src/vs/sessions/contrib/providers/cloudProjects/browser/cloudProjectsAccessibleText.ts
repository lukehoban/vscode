/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';

const accessibleTexts = new WeakMap<HTMLElement, () => string>();

/** Marks an element whose full text can be read in the accessible view; the text is read from the view's data when asked for. */
export function setCloudProjectAccessibleText(element: HTMLElement, getText: () => string): void {
	accessibleTexts.set(element, getText);
	element.dataset.cloudProjectAccessibleText = 'true';
}

/** The text of the closest marked element around `from` (itself included), or undefined when none is. */
export function findCloudProjectAccessibleText(from: Element | null): string | undefined {
	for (let node: Element | null = from; node; node = node.parentElement) {
		if (dom.isHTMLElement(node)) {
			const getText = accessibleTexts.get(node);
			if (getText) {
				return getText();
			}
		}
	}
	return undefined;
}
