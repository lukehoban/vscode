/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';

/** Joins a name with the states that are otherwise only shown visually, skipping the ones that are empty. */
export function joinCloudProjectAriaLabel(name: string, ...states: readonly (string | undefined)[]): string {
	return [name, ...states.filter((state): state is string => !!state)].join(', ');
}

/** The spoken form of the inbox count shown as a badge, or undefined when nothing needs attention. */
export function describeCloudProjectInboxCount(count: number | undefined): string | undefined {
	if (!count || count < 0) {
		return undefined;
	}
	return count === 1 ? localize('cloudProjects.a11y.inboxCountOne', "1 item needs attention") : localize('cloudProjects.a11y.inboxCountMany', "{0} items need attention", count);
}

/** The spoken form of a row's inline action, so that it is known that Enter runs it. Each known action has its own complete sentence. */
export function describeCloudProjectRowAction(label: string | undefined): string | undefined {
	if (!label) {
		return undefined;
	}
	if (label === localize('cloudProjects.retry', "Retry")) {
		return localize('cloudProjects.a11y.rowAction.retry', "press Enter to retry");
	}
	if (label === localize('cloudProjects.create', "Create Project")) {
		return localize('cloudProjects.a11y.rowAction.create', "press Enter to create a project");
	}
	return localize('cloudProjects.a11y.rowAction.other', "press Enter to run the action");
}

/** The preview pane's name, which says which file it shows. */
export function describeCloudProjectPreviewLabel(fileName: string | undefined): string {
	return fileName ? localize('cloudProjects.a11y.previewOf', "Preview of {0}", fileName) : localize('cloudProjects.a11y.preview', "Preview");
}

/** What to announce when the list of files grew since it was last announced, or undefined when it did not. */
export function describeCloudProjectFilesLoaded(previous: number | undefined, current: number): string | undefined {
	if (previous === undefined || current <= previous) {
		return undefined;
	}
	const added = current - previous;
	return added === 1 ? localize('cloudProjects.a11y.fileLoadedOne', "1 more file loaded") : localize('cloudProjects.a11y.filesLoadedMany', "{0} more files loaded", added);
}
