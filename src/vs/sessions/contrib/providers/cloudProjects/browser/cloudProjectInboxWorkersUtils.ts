/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { findCloudProjectElements } from './cloudProjectViewUtils.js';
import { Button } from '../../../../../base/browser/ui/button/button.js';
import { fromNow } from '../../../../../base/common/date.js';
import { DisposableStore } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { defaultButtonStyles } from '../../../../../platform/theme/browser/defaultStyles.js';
import { CloudProjectsWriteOutcome } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsViewModelBase.js';

const maxLabelLength = 200;

/** Text from the service or from agents is shown as one bounded line. */
export function singleLine(value: string): string {
	const collapsed = value.replace(/\s+/gu, ' ').trim();
	return collapsed.length > maxLabelLength ? `${collapsed.slice(0, maxLabelLength)}…` : collapsed;
}

export function relativeTime(value: string | undefined): string | undefined {
	const time = value ? Date.parse(value) : NaN;
	return Number.isNaN(time) ? undefined : fromNow(time, true);
}

/** Adds a button whose click handler is owned by the store. */
export function appendButton(parent: HTMLElement, store: DisposableStore, label: string, run: () => void, options: { readonly secondary?: boolean; readonly disabled?: boolean; readonly ariaLabel?: string; readonly key?: string } = {}): Button {
	const button = store.add(new Button(parent, { ...defaultButtonStyles, secondary: options.secondary ?? true, title: false }));
	button.label = label;
	button.enabled = !options.disabled;
	if (options.ariaLabel) {
		button.element.setAttribute('aria-label', options.ariaLabel);
	}
	if (options.key) {
		button.element.dataset.focusKey = options.key;
	}
	store.add(button.onDidClick(run));
	return button;
}

/** The message of a write that did not finish normally, or `undefined` when it did. */
export function describeWriteOutcome(outcome: CloudProjectsWriteOutcome): string | undefined {
	switch (outcome.kind) {
		case 'done': return undefined;
		case 'pending': return localize('cloudProjects.outcome.pending', "Your change was accepted and is still being applied.");
		case 'released': return localize('cloudProjects.outcome.released', "This item was released, so your answer was not delivered. Answer it again.");
		case 'refused': return localize('cloudProjects.outcome.refused', "The service did not deliver your answer: {0}", singleLine(outcome.message));
		case 'unknown': return localize('cloudProjects.outcome.unknown', "The result is not known. Repeat the same action to resend the request safely.");
		case 'stale': return localize('cloudProjects.outcome.stale', "This changed since you opened it. It was reloaded; review it and try again.");
		case 'alreadyResolved': return localize('cloudProjects.outcome.alreadyResolved', "This item was already resolved.");
		case 'answering': return localize('cloudProjects.outcome.answering', "An answer for this item is already being sent.");
		case 'failed':
			return outcome.code === 'person_token_required'
				? localize('cloudProjects.outcome.personRequired', "This can only be done by signing in as a person. Do it on the web; your draft is kept here.")
				: localize('cloudProjects.outcome.failed', "The request failed: {0}", singleLine(outcome.message));
	}
}

/** A labelled region whose heading is announced to screen readers. */
export function appendSection(parent: HTMLElement, title: string, className: string): { readonly section: HTMLElement; readonly heading: HTMLElement } {
	const section = dom.append(parent, dom.$(`section.${className}`));
	const heading = dom.append(section, dom.$('h2', undefined, title));
	section.setAttribute('aria-label', title);
	return { section, heading };
}

/** Where the focus was inside a view that is about to be rebuilt. */
export interface ICloudProjectFocusState {
	readonly key: string;
	readonly selectionStart: number | null;
	readonly selectionEnd: number | null;
}

/** Remembers the focused control of `root` by its focus key, with the caret and selection of a text field. */
export function captureFocus(root: HTMLElement): ICloudProjectFocusState | undefined {
	const focused = dom.getActiveElement();
	if (!dom.isHTMLElement(focused) || !root.contains(focused) || !focused.dataset.focusKey) {
		return undefined;
	}
	const isText = dom.isHTMLInputElement(focused) && focused.type === 'text' || dom.isHTMLTextAreaElement(focused);
	return {
		key: focused.dataset.focusKey,
		selectionStart: isText ? focused.selectionStart : null,
		selectionEnd: isText ? focused.selectionEnd : null,
	};
}

/** Focuses the control with the given key again and puts the caret and selection back. */
export function restoreFocus(root: HTMLElement, state: ICloudProjectFocusState | undefined): void {
	if (!state) {
		return;
	}
	for (const element of findCloudProjectElements(root, candidate => candidate.dataset.focusKey !== undefined)) {
		if (element.dataset.focusKey === state.key) {
			element.focus();
			if (state.selectionStart !== null && (dom.isHTMLInputElement(element) || dom.isHTMLTextAreaElement(element))) {
				try {
					element.setSelectionRange(state.selectionStart, state.selectionEnd ?? state.selectionStart);
				} catch {
					// Some input types have no selection.
				}
			}
			return;
		}
	}
}
