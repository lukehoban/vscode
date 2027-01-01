/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { MarkdownString } from '../../../../../../base/common/htmlContent.js';
import { localize } from '../../../../../../nls.js';
import { IChatProgress, IChatToolInvocationSerialized } from '../../../../chat/common/chatService/chatService.js';
import { IChatSessionHistoryItem } from '../../../../chat/common/chatSessionsService.js';
import { ToolDataSource } from '../../../../chat/common/tools/languageModelToolsService.js';
import { ICloudProjectMessage } from './cloudProjects.js';
import { classifyCloudProjectsTool } from './cloudProjectsToolCards.js';
import { CloudProjectsChatTurnPart, ICloudProjectPendingInput, ICloudProjectPendingPermission, ICloudProjectsChatTurn, neutralizeExternalCloudProjectImages } from './cloudProjectsChat.js';

/** Data a permission button carries back to the agent in `acceptedConfirmationData` or `rejectedConfirmationData`. */
export interface ICloudProjectsPermissionConfirmationData {
	readonly kind: 'cloudProjectsPermission';
	readonly permissionId: string;
}

/** Data the Decline button of a question carries back; the other button means the user replies in the input instead. */
export interface ICloudProjectsQuestionConfirmationData {
	readonly kind: 'cloudProjectsQuestion';
	readonly requestId: string;
}

const inlineImageTypes = new Set(['image/png', 'image/jpeg', 'image/gif', 'image/webp']);
const base64Pattern = /^[A-Za-z0-9+/]+={0,2}$/u;

/** A tool name as plain words, such as "Delegate review" for `delegate_review` or `delegateReview`. */
export function describeCloudProjectsToolName(name: string): string {
	const words = name.replace(/([a-z\d])([A-Z])/gu, '$1 $2').replace(/[_\-.\s]+/gu, ' ').trim().toLowerCase();
	return words ? words.charAt(0).toUpperCase() + words.slice(1) : name;
}

function toolStatusIsDone(status: string): boolean {
	const normalized = status.toLowerCase();
	return normalized !== 'running' && normalized !== 'pending' && normalized !== 'in_progress' && normalized !== 'started';
}

function toolStatusIsError(tool: ICloudProjectMessage['tools'][number]): boolean {
	const normalized = tool.status.toLowerCase();
	return !!tool.error || normalized === 'failed' || normalized === 'error';
}

function neutralize(text: string): string {
	return neutralizeExternalCloudProjectImages(
		text,
		(alt, host) => alt
			? localize('cloudProjects.chat.externalImage', "[Image: {0} (from {1}, not loaded)]", alt, host)
			: localize('cloudProjects.chat.externalImageNoAlt', "[Image from {0}, not loaded]", host),
		alt => alt
			? localize('cloudProjects.chat.unavailableImage', "[Image: {0} (not loaded)]", alt)
			: localize('cloudProjects.chat.unavailableImageNoAlt', "[Image not loaded]"),
	);
}

/** Agent-authored markdown is untrusted: it is never trusted, renders no raw HTML, and loads no external image. */
export function createCloudProjectsMarkdown(text: string): MarkdownString {
	return new MarkdownString(neutralize(text), { isTrusted: false, supportHtml: false });
}

export function createCloudProjectsToolInvocation(tool: ICloudProjectMessage['tools'][number]): IChatToolInvocationSerialized {
	const isComplete = toolStatusIsDone(tool.status);
	const isError = toolStatusIsError(tool);
	const outputText = tool.error ?? tool.output;
	const invocationMessage = tool.progressMessage && !isComplete ? tool.progressMessage : describeCloudProjectsToolName(tool.name);
	return {
		kind: 'toolInvocationSerialized',
		presentation: undefined,
		invocationMessage: new MarkdownString().appendText(invocationMessage),
		originMessage: undefined,
		pastTenseMessage: new MarkdownString().appendText(describeCloudProjectsToolName(tool.name)),
		resultDetails: tool.input !== undefined || outputText !== undefined ? {
			input: tool.input ?? '',
			output: outputText !== undefined ? [{ type: 'embed', isText: true, value: outputText }] : [],
			isError: isError || undefined,
		} : undefined,
		isConfirmed: true,
		isComplete,
		toolCallId: tool.id,
		toolId: tool.name,
		source: ToolDataSource.Internal,
	};
}

/** What cards need to link back into Cloud Projects. */
export interface ICloudProjectsCardContext {
	readonly projectName?: string;
	readonly coordinatorSessionId?: string;
}

export const CLOUD_PROJECTS_OPEN_SESSION_COMMAND = 'cloudProjects.chat.openSession';
export const CLOUD_PROJECTS_REVIEW_PROPOSAL_COMMAND = 'cloudProjects.chat.reviewProposal';
export const CLOUD_PROJECTS_OPEN_PROJECT_SETTINGS_COMMAND = 'cloudProjects.chat.openProjectSettings';

/** A link that runs one of the commands above; only those are enabled in the card, so the link can't run anything else. */
function appendCommandLink(text: MarkdownString, label: string, command: string, args: readonly string[]): void {
	const uri = `command:${command}?${encodeURIComponent(JSON.stringify(args))}`;
	text.appendMarkdown(`[${label.replace(/[[\]\\]/gu, '\\$&')}](${uri})`);
}

/** A tool call as a card when it means more to the person than a tool row, otherwise as the ordinary tool row. */
export function createCloudProjectsToolPart(tool: ICloudProjectMessage['tools'][number], context?: ICloudProjectsCardContext): IChatProgress {
	const card = classifyCloudProjectsTool(tool);
	const text = new MarkdownString(undefined, { isTrusted: { enabledCommands: [CLOUD_PROJECTS_OPEN_SESSION_COMMAND, CLOUD_PROJECTS_REVIEW_PROPOSAL_COMMAND, CLOUD_PROJECTS_OPEN_PROJECT_SETTINGS_COMMAND] }, supportHtml: false });
	const coordinator = context?.coordinatorSessionId;
	switch (card.kind) {
		case 'kit':
			text.appendMarkdown('**').appendText(localize('cloudProjects.chat.kitTeam', "{0} team", card.kitName)).appendMarkdown('**');
			for (const lane of card.lanes) {
				text.appendMarkdown('\n- ').appendText(lane.title || lane.name);
				// The card only offers Review; applying a proposal is left to the Automations section.
				if (coordinator && lane.proposalId) {
					text.appendText(' ');
					appendCommandLink(text, localize('cloudProjects.chat.reviewProposal', "Review"), CLOUD_PROJECTS_REVIEW_PROPOSAL_COMMAND, [coordinator, lane.proposalId]);
				}
			}
			return { kind: 'markdownContent', content: text };
		case 'memoryUpdated':
			text.appendText(context?.projectName
				? localize('cloudProjects.chat.memoryUpdatedFor', "Updated memory for {0}", context.projectName)
				: localize('cloudProjects.chat.memoryUpdated', "Updated project memory"));
			if (coordinator) {
				text.appendText(' ');
				appendCommandLink(text, localize('cloudProjects.chat.openMemorySettings', "Open Settings"), CLOUD_PROJECTS_OPEN_PROJECT_SETTINGS_COMMAND, [coordinator]);
			}
			return { kind: 'markdownContent', content: text };
		case 'messagedSession':
			text.appendText(localize('cloudProjects.chat.messagedSession', "Messaged session"));
			if (coordinator) {
				text.appendText(' ');
				appendCommandLink(text, localize('cloudProjects.chat.openMessagedSession', "Open"), CLOUD_PROJECTS_OPEN_SESSION_COMMAND, [coordinator, card.sessionId]);
			}
			return { kind: 'markdownContent', content: text };
		default:
			return createCloudProjectsToolInvocation(tool);
	}
}

function createImagePart(image: ICloudProjectMessage['images'][number]): IChatProgress {
	if (image.expired) {
		return { kind: 'markdownContent', content: new MarkdownString().appendText(localize('cloudProjects.chat.expiredImage', "[This image has expired.]")) };
	}
	const contentType = image.contentType?.toLowerCase();
	if (contentType && image.data && inlineImageTypes.has(contentType) && base64Pattern.test(image.data)) {
		return { kind: 'markdownContent', content: new MarkdownString(`![](data:${contentType};base64,${image.data})`, { isTrusted: false, supportHtml: false }) };
	}
	return { kind: 'markdownContent', content: new MarkdownString().appendText(localize('cloudProjects.chat.unavailableAttachment', "[An image is not available.]")) };
}

/** Converts one part of a turn's response into what the chat surface renders. */
export function createCloudProjectsResponsePart(part: CloudProjectsChatTurnPart, context?: ICloudProjectsCardContext): IChatProgress {
	switch (part.kind) {
		case 'text':
			return { kind: 'markdownContent', content: createCloudProjectsMarkdown(part.text) };
		case 'tool':
			return createCloudProjectsToolPart(part.tool, context);
		case 'image':
			return createImagePart(part.image);
	}
}

/**
 * Starts a paragraph when a part continues the words or images of another message. The chat joins neighbouring
 * markdown as it is, which is right for pieces of one message but would run two messages together.
 */
export function separateCloudProjectsMessages(previous: CloudProjectsChatTurnPart | undefined, next: CloudProjectsChatTurnPart, progress: IChatProgress): IChatProgress {
	if (!previous || previous.kind === 'tool' || next.kind === 'tool' || previous.messageId === next.messageId || progress.kind !== 'markdownContent') {
		return progress;
	}
	return { ...progress, content: { ...progress.content, value: `\n\n${progress.content.value}` } };
}

export function createCloudProjectsQuestionPart(input: ICloudProjectPendingInput, isWorker = false): IChatProgress {
	const lines = [input.question];
	if (input.choices.length) {
		lines.push('', ...input.choices.map(choice => `- ${choice.replace(/\n/gu, ' ')}`));
	}
	lines.push('', input.allowFreeform
		? localize('cloudProjects.chat.answerFreeform', "Reply to answer, or decline to answer.")
		: localize('cloudProjects.chat.answerChoice', "Reply with one of the choices to answer, or decline to answer."));
	const data: ICloudProjectsQuestionConfirmationData = { kind: 'cloudProjectsQuestion', requestId: input.id };
	return {
		kind: 'confirmation',
		title: isWorker
			? localize('cloudProjects.chat.questionTitle.worker', "Question from the worker")
			: localize('cloudProjects.chat.questionTitle', "Question from the coordinator"),
		message: createCloudProjectsMarkdown(lines.join('\n')),
		data,
		buttons: [localize('cloudProjects.chat.decline', "Decline"), localize('cloudProjects.chat.replyInstead', "Reply Instead")],
	};
}

export function isCloudProjectsQuestionConfirmationData(value: unknown): value is ICloudProjectsQuestionConfirmationData {
	return typeof value === 'object' && value !== null && (value as ICloudProjectsQuestionConfirmationData).kind === 'cloudProjectsQuestion'
		&& typeof (value as ICloudProjectsQuestionConfirmationData).requestId === 'string';
}

export function createCloudProjectsPermissionPart(permission: ICloudProjectPendingPermission): IChatProgress {
	const data: ICloudProjectsPermissionConfirmationData = { kind: 'cloudProjectsPermission', permissionId: permission.id };
	return {
		kind: 'confirmation',
		title: permission.title || localize('cloudProjects.chat.permissionTitle', "Permission requested"),
		message: createCloudProjectsMarkdown(permission.descriptionShortened
			? `${permission.description ?? ''}\n\n${localize('cloudProjects.chat.permissionShortened', "_This request was shortened, so it can't be allowed here. You can still deny it._")}`
			: permission.description ?? ''),
		data,
		buttons: [localize('cloudProjects.chat.allow', "Allow"), localize('cloudProjects.chat.deny', "Deny")],
	};
}

export function isCloudProjectsPermissionConfirmationData(value: unknown): value is ICloudProjectsPermissionConfirmationData {
	return typeof value === 'object' && value !== null && (value as ICloudProjectsPermissionConfirmationData).kind === 'cloudProjectsPermission'
		&& typeof (value as ICloudProjectsPermissionConfirmationData).permissionId === 'string';
}

export interface ICloudProjectsHistoryOptions {
	readonly participant: string;
	readonly modelId?: string;
	readonly context?: ICloudProjectsCardContext;
	readonly pendingInput?: ICloudProjectPendingInput;
	readonly pendingPermission?: ICloudProjectPendingPermission;
	readonly isWorker?: boolean;
}

/** The turns of a transcript, then what the coordinator waits for, as history the chat surface can restore. */
export function createCloudProjectsHistory(turns: readonly ICloudProjectsChatTurn[], options: ICloudProjectsHistoryOptions): IChatSessionHistoryItem[] {
	const history: IChatSessionHistoryItem[] = [];
	turns.forEach((turn, index) => {
		const isLast = index === turns.length - 1;
		const parts = turn.response.map((part, partIndex) => separateCloudProjectsMessages(turn.response[partIndex - 1], part, createCloudProjectsResponsePart(part, options.context)));
		if (isLast) {
			if (options.pendingInput) {
				parts.push(createCloudProjectsQuestionPart(options.pendingInput, options.isWorker));
			}
			if (options.pendingPermission) {
				parts.push(createCloudProjectsPermissionPart(options.pendingPermission));
			}
		}
		if (turn.request) {
			history.push({
				id: turn.id,
				type: 'request',
				prompt: turn.request.text,
				participant: options.participant,
				timestamp: turn.request.timestamp,
			});
		} else if (parts.length) {
			// Replies the person did not ask for in this transcript need a request to hang from, or the chat drops them.
			// It is hidden and has no words, so nothing the person never said or that was kept from them is shown.
			history.push({
				id: turn.id,
				type: 'request',
				prompt: '',
				participant: options.participant,
				timestamp: turn.timestamp,
				isSystemInitiated: true,
				isRequestHidden: true,
			});
		}
		// A running turn is still recorded as complete history; the chat's status shows that it works.
		if (parts.length) {
			history.push({ type: 'response', parts, participant: options.participant, completedAt: turn.timestamp });
		}
	});
	return history;
}

/**
 * What to show for a tool call while its turn streams. A running call is a
 * progress line that is replaced in place whenever its text changes; when it
 * finishes the line is removed and the finished card takes its place. `shown`
 * remembers what was last emitted per call, so a poll that changed nothing emits nothing.
 */
export function getCloudProjectsToolProgress(shown: Map<string, string>, tool: ICloudProjectMessage['tools'][number], context?: ICloudProjectsCardContext): IChatProgress[] {
	const kind = classifyCloudProjectsTool(tool).kind;
	if (kind === 'hidden' || kind === 'memoryUpdated' && shown.has('\0memory') && shown.get('\0memory') !== tool.id) {
		return [];
	}
	if (kind === 'memoryUpdated') {
		shown.set('\0memory', tool.id);
	}
	const id = `tool:${tool.id}`;
	const previous = shown.get(tool.id);
	if (toolStatusIsDone(tool.status)) {
		if (previous === 'done') {
			return [];
		}
		shown.set(tool.id, 'done');
		const card = createCloudProjectsToolPart(tool, context);
		return previous === undefined ? [card] : [{ kind: 'progressMessage', id, remove: true, content: new MarkdownString() }, card];
	}
	const text = tool.progressMessage ?? describeCloudProjectsToolName(tool.name);
	if (previous === text) {
		return [];
	}
	shown.set(tool.id, text);
	return [{ kind: 'progressMessage', id, content: new MarkdownString().appendText(text) }];
}
