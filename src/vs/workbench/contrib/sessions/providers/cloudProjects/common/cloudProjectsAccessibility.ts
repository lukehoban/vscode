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

/** The inline actions a tree row can offer. */
export type CloudProjectRowActionId = 'retry' | 'createProject';

/** The spoken form of a row's inline action, so that it is known that Enter runs it. Each known action has its own complete sentence. */
export function describeCloudProjectRowAction(id: CloudProjectRowActionId | undefined): string | undefined {
	switch (id) {
		case undefined: return undefined;
		case 'retry': return localize('cloudProjects.a11y.rowAction.retry', "press Enter to retry");
		case 'createProject': return localize('cloudProjects.a11y.rowAction.create', "press Enter to create a project");
		default: return localize('cloudProjects.a11y.rowAction.other', "press Enter to run the action");
	}
}

/** The preview pane's name, which says which file it shows. */
export function describeCloudProjectPreviewLabel(fileName: string | undefined): string {
	return fileName ? localize('cloudProjects.a11y.previewOf', "Preview of {0}", fileName) : localize('cloudProjects.a11y.preview', "Preview");
}

/** What to announce after the person asked for more files: how many arrived, or undefined when none did. */
export function describeCloudProjectFilesLoaded(previous: number | undefined, current: number): string | undefined {
	if (previous === undefined || current <= previous) {
		return undefined;
	}
	const added = current - previous;
	return added === 1 ? localize('cloudProjects.a11y.fileLoadedOne', "1 more file loaded") : localize('cloudProjects.a11y.filesLoadedMany', "{0} more files loaded", added);
}

/** The Cloud Projects surfaces that have their own accessibility help. */
export type CloudProjectsHelpArea = 'tree' | 'inbox' | 'workers' | 'overview' | 'library' | 'automations' | 'settings';

/** Focus decides which help is shown: the tree when focus is in it, else the page that contains focus, else none. */
export function chooseCloudProjectsHelpArea(focusInTree: boolean, focusedPageArea: CloudProjectsHelpArea | undefined): CloudProjectsHelpArea | undefined {
	return focusInTree ? 'tree' : focusedPageArea;
}

/** The accessibility help for a Cloud Projects surface: what it is, then how to use it with the keyboard. */
export function getCloudProjectsAccessibilityHelp(area: CloudProjectsHelpArea): string {
	const common = localize('cloudProjects.help.common', "Changes such as new items or finished actions are announced once when they happen, not each time the view refreshes in the background. Press Escape to close a menu.");
	switch (area) {
		case 'tree':
			return [
				localize('cloudProjects.help.tree', "You are in the Cloud Projects tree. Each project lists its Inbox, its sessions and its other pages. Use the Up and Down Arrow keys to move, the Right and Left Arrow keys to expand or collapse, and Enter to open the focused item."),
				localize('cloudProjects.help.treeActions', "Press Shift+F10 or the Context Menu key on a row to open its actions. A row with a button, such as Retry or Sign In, can be activated with Enter."),
				common,
			].join('\n\n');
		case 'inbox':
			return [
				localize('cloudProjects.help.inbox', "You are in the project Inbox, which lists the questions and approvals that need you. Use Tab to move between controls. The Open and History tabs are changed with the Left and Right Arrow keys."),
				localize('cloudProjects.help.inboxAnswer', "Each item is a list entry with its own heading. Choose an option with the Arrow keys for single choices, or Space for multiple choices, then press Tab to reach the Send button. The result is announced after you send."),
				common,
			].join('\n\n');
		case 'workers':
			return [
				localize('cloudProjects.help.workers', "You are in the project Sessions view, which lists the sessions the coordinator started. Use Tab to move between the section toggles, sessions and their actions. Press Enter on a session to open it."),
				common,
			].join('\n\n');
		case 'overview':
			return [
				localize('cloudProjects.help.overview', "You are in the project Overview. It is a set of headed sections. Use your screen reader's heading navigation to move between them. The chart is also available as a list of values."),
				common,
			].join('\n\n');
		case 'library':
			return [
				localize('cloudProjects.help.library', "You are in the project Library. Use Tab to move to a file and press Enter to preview it. The preview is announced when it is ready, and a toggle between the source and the rendered view appears when both are available. Images show their name instead of loading from outside sources."),
				common,
			].join('\n\n');
		case 'automations':
			return [
				localize('cloudProjects.help.automations', "You are in the project Automations view. Use Tab to move between automations and their actions. Press Enter on an action to run, edit or delete an automation. Saving, running, stopping and deleting are announced."),
				localize('cloudProjects.help.automationForm', "In the automation form, each field has a label and any problem is announced when it appears. The schedule preview updates as you type and is read after you pause. Use the Cancel button to leave the form without saving."),
				common,
			].join('\n\n');
		case 'settings':
			return [
				localize('cloudProjects.help.settings', "You are in Settings. Each section has a heading. Use Tab to move between controls. Changes are saved with the button in each section, and the result is announced. Focus stays on the control you used."),
				common,
			].join('\n\n');
	}
}
