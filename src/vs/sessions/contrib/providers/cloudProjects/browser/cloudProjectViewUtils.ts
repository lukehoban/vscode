/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectPage.css';
import * as dom from '../../../../../base/browser/dom.js';
import { Button } from '../../../../../base/browser/ui/button/button.js';
import { CodeWindow } from '../../../../../base/browser/window.js';
import { fromNow } from '../../../../../base/common/date.js';
import { ThemeIcon } from '../../../../../base/common/themables.js';
import { Codicon } from '../../../../../base/common/codicons.js';
import { localize } from '../../../../../nls.js';
import { defaultButtonStyles } from '../../../../../platform/theme/browser/defaultStyles.js';
import { DisposableStore, IDisposable, toDisposable } from '../../../../../base/common/lifecycle.js';
import { CLOUD_PROJECTS_DOUBLE_CLICK_GUARD_MS, shouldSwallowCloudProjectsBackdropPress } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsModel.js';
import { CloudProjectsListStatus } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsPagedModel.js';

const maxLabelLength = 200;

/** Text from the service or from agents is shown as one bounded line. */
export function singleLine(value: string): string {
	const collapsed = value.replace(/\s+/gu, ' ').trim();
	return collapsed.length > maxLabelLength ? `${collapsed.slice(0, maxLabelLength)}…` : collapsed;
}

/** The first letter in upper case, for service text shown as a sentence. */
export function capitalizeFirst(value: string): string {
	return value.charAt(0).toUpperCase() + value.slice(1);
}

export function relativeTime(value: string | undefined): string | undefined {
	const time = value ? Date.parse(value) : NaN;
	return Number.isNaN(time) ? undefined : fromNow(time, true);
}

export function formatBytes(bytes: number): string {
	if (bytes < 1024) {
		return localize('cloudProjects.view.bytes', "{0} B", bytes);
	}
	return bytes < 1024 * 1024
		? localize('cloudProjects.view.kilobytes', "{0} KB", (bytes / 1024).toFixed(1))
		: localize('cloudProjects.view.megabytes', "{0} MB", (bytes / (1024 * 1024)).toFixed(1));
}

/** The message of a state that replaces the content of a view, or `undefined` while the content is shown. */
export function getListStatusMessage(status: CloudProjectsListStatus, what: 'overview' | 'library'): string | undefined {
	switch (status) {
		case CloudProjectsListStatus.Loading:
			return what === 'library' ? localize('cloudProjects.view.loadingLibrary', "Loading the library…") : localize('cloudProjects.view.loadingOverview', "Loading the overview…");
		case CloudProjectsListStatus.SignedOut:
			return localize('cloudProjects.view.signedOut', "Sign in to GitHub to see this project.");
		case CloudProjectsListStatus.Unavailable:
			return what === 'library'
				? localize('cloudProjects.view.libraryUnavailable', "Library unavailable. Cloud Projects doesn't offer a Library for this account yet.")
				: localize('cloudProjects.view.overviewUnavailable', "The overview is unavailable. Try again in a moment.");
		case CloudProjectsListStatus.NoAccess:
			return localize('cloudProjects.view.noAccess', "You don't have access to this project.");
		case CloudProjectsListStatus.NotFound:
			return localize('cloudProjects.view.notFound', "This project no longer exists.");
		case CloudProjectsListStatus.Error:
			return what === 'library' ? localize('cloudProjects.view.libraryError', "Couldn't load the library.") : localize('cloudProjects.view.overviewError', "Couldn't load the overview.");
		default:
			return undefined;
	}
}

/** Whether a retry makes sense for the status. */
export function canRetryListStatus(status: CloudProjectsListStatus): boolean {
	return status === CloudProjectsListStatus.Error || status === CloudProjectsListStatus.Unavailable || status === CloudProjectsListStatus.SignedOut;
}

let nextHeadingId = 0;

/** Appends a section whose heading names it, so screen readers list it as a landmark. */
export function appendSection(parent: HTMLElement, title: string): HTMLElement {
	const section = dom.append(parent, dom.$('section.cloud-project-section'));
	const heading = dom.append(section, dom.$('h2', undefined, title));
	heading.id = `cloud-project-heading-${nextHeadingId++}`;
	section.setAttribute('aria-labelledby', heading.id);
	return section;
}

export function appendIcon(parent: HTMLElement, icon: ThemeIcon): HTMLElement {
	// Icons carry no meaning on their own; the text beside them does.
	const element = dom.append(parent, dom.$('span'));
	element.className = ThemeIcon.asClassName(icon);
	element.setAttribute('aria-hidden', 'true');
	return element;
}

/** Appends a native dropdown with the arrow that the workbench styles hide. Hide `field`, not `select`, so the arrow goes with it. */
export function appendSelect(parent: HTMLElement, ariaLabel?: string): { readonly field: HTMLElement; readonly select: HTMLSelectElement } {
	const field = dom.append(parent, dom.$('.cloud-project-select'));
	const select = dom.append(field, dom.$<HTMLSelectElement>('select'));
	if (ariaLabel) {
		select.setAttribute('aria-label', ariaLabel);
	}
	appendIcon(field, Codicon.chevronDown);
	return { field, select };
}

/** Appends the Refresh button that ends the header of every page. It is an icon, which leaves the room to the project name. */
export function appendRefreshButton(parent: HTMLElement, store: DisposableStore, run: () => void): Button {
	const label = localize('cloudProjects.view.refresh', "Refresh");
	const button = store.add(new Button(parent, { ...defaultButtonStyles, secondary: true, title: label, ariaLabel: label }));
	button.icon = Codicon.refresh;
	button.element.classList.add('cloud-project-refresh');
	button.element.dataset.key = 'refresh';
	button.element.dataset.focusKey = 'refresh';
	store.add(button.onDidClick(run));
	return button;
}

export const loadingIcon = ThemeIcon.modify(Codicon.loading, 'spin');

/** The elements below `root`, in document order, for which `matches` holds. */
export function findCloudProjectElements(root: HTMLElement, matches: (element: HTMLElement) => boolean): HTMLElement[] {
	const found: HTMLElement[] = [];
	const walker = root.ownerDocument.createTreeWalker(root, NodeFilter.SHOW_ELEMENT);
	for (let node = walker.nextNode(); node; node = walker.nextNode()) {
		if (dom.isHTMLElement(node) && matches(node)) {
			found.push(node);
		}
	}
	return found;
}

/**
 * Swallows a press on a modal editor's backdrop for a moment, so the second click of a double-click on a row that opens a modal does
 * not close it again. The listener runs in the capture phase, before the modal's own handler, and removes itself after the guard time.
 */
export function guardModalBackdropAfterOpen(targetWindow: CodeWindow): IDisposable {
	const openedAt = Date.now();
	const listener = (e: MouseEvent) => {
		const target = e.target;
		const onBackdrop = dom.isHTMLElement(target) && target.classList.contains('monaco-modal-editor-block');
		if (shouldSwallowCloudProjectsBackdropPress(onBackdrop, Date.now() - openedAt)) {
			dom.EventHelper.stop(e, true);
		}
	};
	targetWindow.addEventListener('mousedown', listener, true);
	const timer = targetWindow.setTimeout(() => targetWindow.removeEventListener('mousedown', listener, true), CLOUD_PROJECTS_DOUBLE_CLICK_GUARD_MS);
	return toDisposable(() => {
		targetWindow.clearTimeout(timer);
		targetWindow.removeEventListener('mousedown', listener, true);
	});
}
