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
export type CloudProjectsHelpArea = 'tree' | 'list' | 'inbox' | 'workers' | 'overview' | 'library' | 'automations' | 'settings';

/** Focus decides which help is shown: the tree when focus is in it, else the page that contains focus, else none. */
export function chooseCloudProjectsHelpArea(focusInTree: boolean, focusedPageArea: CloudProjectsHelpArea | undefined): CloudProjectsHelpArea | undefined {
	return focusInTree ? 'tree' : focusedPageArea;
}

/** The accessibility help for a Cloud Projects surface: what it is, then how to use it with the keyboard. */
export function getCloudProjectsAccessibilityHelp(area: CloudProjectsHelpArea): string {
	const common = localize('cloudProjects.help.common', "Changes such as new items or finished actions are announced once when they happen, not each time the view refreshes in the background. Press Escape to close a menu.");
	const accessibleView = area === 'inbox' || area === 'overview' || area === 'library' || area === 'automations' ? getCloudProjectsAccessibleViewHint() : undefined;
	return [getCloudProjectsAreaHelp(area, common), accessibleView].filter((part): part is string => !!part).join('\n\n');
}

function getCloudProjectsAreaHelp(area: CloudProjectsHelpArea, common: string): string {
	switch (area) {
		case 'tree':
			return [
				localize('cloudProjects.help.tree', "You are in the Cloud Projects tree. Each project lists its Inbox, its sessions and its other pages. Use the Up and Down Arrow keys to move, the Right and Left Arrow keys to expand or collapse, and Enter to open the focused item."),
				localize('cloudProjects.help.treeActions', "Press Shift+F10 or the Context Menu key on a row to open its actions. A row with a button, such as Retry or Sign In, can be activated with Enter."),
				common,
			].join('\n\n');
		case 'list':
			return [
				localize('cloudProjects.help.list', "You are in the list of Cloud Projects. Each row is a project, and says how many items need attention. Use the Up and Down Arrow keys to move and Enter to open the project's coordinator chat. Its Overview, Inbox, Workers, Library and Automations are tabs beside the chat."),
				localize('cloudProjects.help.listActions', "Press Shift+F10 or the Context Menu key on a project to open its actions, such as Open Inbox and Project Settings. Tab moves to the Project Settings button of the focused project. A row with a button, such as Retry or Sign In, can be activated with Enter."),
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

const maxAccessibleTextLength = 200_000;

/** The text of an accessible view: a title, then each non-empty part as its own paragraph. Text beyond the limit is cut, and a line says so. */
export function buildCloudProjectAccessibleText(title: string, ...parts: readonly (string | undefined)[]): string {
	const text = [title, ...parts.map(part => part?.trim()).filter((part): part is string => !!part)].join('\n\n');
	if (text.length <= maxAccessibleTextLength) {
		return text;
	}
	return `${text.slice(0, maxAccessibleTextLength)}\n\n${localize('cloudProjects.accessibleText.cut', "The rest of this text is not shown here.")}`;
}

/** A question with its choices, one per line, so the options can be read before answering. */
export function describeCloudProjectQuestionText(question: { readonly text: string; readonly multiple?: boolean; readonly choices: readonly { readonly label: string }[] }): string {
	if (!question.choices.length) {
		return question.text;
	}
	const choices = question.choices.map(choice => `- ${choice.label}`);
	return [question.text, question.multiple ? localize('cloudProjects.accessibleText.choicesMultiple', "Choices (more than one allowed):") : localize('cloudProjects.accessibleText.choices', "Choices:"), ...choices].join('\n');
}

/** The accessibility help for the list of projects that need attention. */
export function getCloudProjectsNeedsAttentionHelp(): string {
	return [
		localize('cloudProjects.help.needsAttention', "You are in the list of projects that need attention. Each entry names a project and how many items are waiting in its Inbox, and how many are snoozed. Use the Up and Down Arrow keys to move and Enter to open the Inbox of the focused project."),
		localize('cloudProjects.help.needsAttentionPartial', "When the list says it is incomplete, some projects with waiting items could not be listed. Press Escape to close the list and return to where you were."),
		localize('cloudProjects.help.needsAttentionAnnounce', "The list is read when it opens and is not refreshed while it is open."),
	].join('\n\n');
}

/** Describes what the accessible view of long text offers, for the help of the pages that have such text. */
export function getCloudProjectsAccessibleViewHint(): string {
	return localize('cloudProjects.help.accessibleView', "Where an item has long text, press Alt+F2 on it to read the full text in the accessible view. Escape closes it and returns focus to the item.");
}

/** The fields of a proposal, one block each: the field, then its value before and after. Says when the comparison is incomplete, as the page does. */
export function describeCloudProjectProposalChangesText(detail: { readonly comparisonComplete: boolean; readonly truncated?: boolean; readonly changes: readonly { readonly field: string; readonly before: string | undefined; readonly after: string | undefined }[] }): string {
	const unavailable = localize('cloudProjects.accessibleText.unavailable', "(unavailable)");
	const none = localize('cloudProjects.accessibleText.none', "(none)");
	const value = (text: string | undefined) => text === undefined ? unavailable : text || none;
	return [
		detail.truncated ? localize('cloudProjects.accessibleText.truncated', "This proposal is larger than can be shown here, so some values are unavailable. Review it on GitHub.") : undefined,
		detail.comparisonComplete ? undefined : localize('cloudProjects.accessibleText.incomplete', "The current automation could not be compared with this proposal, so only the proposed values may be shown."),
		detail.changes.length ? undefined : localize('cloudProjects.accessibleText.noChanges', "No changes to show."),
		...detail.changes.map(change => [
			change.field,
			localize('cloudProjects.accessibleText.before', "Before: {0}", value(change.before)),
			localize('cloudProjects.accessibleText.after', "After: {0}", value(change.after)),
		].join('\n')),
	].filter((part): part is string => !!part).join('\n\n');
}
