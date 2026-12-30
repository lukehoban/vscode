/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { ICloudProjectMessage } from './cloudProjects.js';

/*
 * A message with the role "user" was not necessarily written by the person: the service also uses it for
 * automation runs, follow-ups, inbox traffic and messages between sessions. These rules decide which of
 * those the person should see. The marker formats come from the shipping mobile client and are not checked
 * against the server, so anything that doesn't match exactly is shown or hidden on the safe side described
 * for each rule. All message text is untrusted and is never executed or logged.
 */

const noResponseText = 'No response was returned.';
const hiddenSources = /^(followup|inbox|worker|system-notification|agent-.+)$/u;
const quietOpeners = ['<local_work_ready>', '<coordinator_reply>', '<inbox_notice>'];
const inboxDelivery = /^\d+ inbox items?, delivered in full/u;
const crossSessionOpener = /^<(?:cross_session_message|cross_workspace_message)>/u;
const fromSessionLine = /^from_session_id:/mu;
const setupMarker = /^Project coordinator v\d+\.\s+You coordinate one person's Project/u;
const setupSeparator = /\n---\n/u;
const inboxReplyEnvelope = /^<inbox_reply>\s*<untrusted_data_(?<id>[0-9a-f]{12})(?:\s[^>]*)?>(?<json>[\s\S]*?)<\/untrusted_data_\k<id>>\s*<\/inbox_reply>$/u;

/**
 * The person's own words inside an `<inbox_reply>` envelope, or `undefined` when the envelope doesn't parse
 * exactly (the message is then hidden). The reply field name is not verified, so a few are accepted.
 */
export function parseCloudProjectsInboxReply(text: string): string | undefined {
	const match = inboxReplyEnvelope.exec(text.trim());
	if (!match?.groups) {
		return undefined;
	}
	let parsed: unknown;
	try {
		parsed = JSON.parse(match.groups.json);
	} catch {
		return undefined;
	}
	if (typeof parsed === 'string') {
		return parsed || undefined;
	}
	if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) {
		return undefined;
	}
	const record = parsed as Record<string, unknown>;
	for (const key of ['text', 'reply', 'message']) {
		if (typeof record[key] === 'string' && record[key]) {
			return record[key];
		}
	}
	return undefined;
}

/** Why a user message is the person's or not, in the order the rules apply. */
export type CloudProjectsUserMessageKind = 'person' | 'hidden' | 'hiddenOpener' | 'inboxReply' | 'setup';

function classifyUserMessage(message: ICloudProjectMessage, canBeSetup: boolean): { kind: CloudProjectsUserMessageKind; text?: string } {
	const text = message.text.trimStart();
	// Rule 3 exception: an inbox reply is the person's even when the service sent it as an inbox message.
	if (text.startsWith('<inbox_reply>')) {
		const reply = parseCloudProjectsInboxReply(message.text);
		return reply ? { kind: 'inboxReply', text: reply } : { kind: 'hidden' };
	}
	if (message.quiet || message.automationRunId) {
		return { kind: 'hidden' };
	}
	if (message.source && hiddenSources.test(message.source)) {
		return { kind: 'hiddenOpener' };
	}
	if (text.startsWith('<inbox_response>') || text.startsWith('<inbox_question>')) {
		return { kind: 'hidden' };
	}
	if (!message.source && (quietOpeners.some(opener => text.startsWith(opener)) || inboxDelivery.test(text)
		|| crossSessionOpener.test(text) && fromSessionLine.test(text))) {
		return { kind: 'hiddenOpener' };
	}
	if (canBeSetup && setupMarker.test(text)) {
		const separator = setupSeparator.exec(text);
		const joined = separator ? text.slice(separator.index + separator[0].length).trim() : '';
		return joined ? { kind: 'setup', text: joined } : { kind: 'setup' };
	}
	return { kind: 'person' };
}

/**
 * Removes what the person did not write from the transcript and keeps the replies. The setup turn is only
 * recognized when the start of the whole history is loaded (`history.before` is null).
 */
export function presentCloudProjectsMessages(messages: readonly ICloudProjectMessage[], options: { readonly isStartOfHistory: boolean }): readonly ICloudProjectMessage[] {
	const result: ICloudProjectMessage[] = [];
	let seenUser = false;
	let openerHidden = false;
	for (const message of messages) {
		if (message.role !== 'user') {
			if (openerHidden && message.text.trim() === noResponseText) {
				continue;
			}
			result.push(message);
			continue;
		}
		const canBeSetup = options.isStartOfHistory && !seenUser;
		seenUser = true;
		const classified = classifyUserMessage(message, canBeSetup);
		openerHidden = classified.kind === 'hiddenOpener';
		switch (classified.kind) {
			case 'person':
				result.push(message);
				break;
			case 'inboxReply':
				result.push({ ...message, text: classified.text ?? message.text });
				break;
			case 'setup':
				if (classified.text) {
					result.push({ ...message, text: classified.text });
				}
				break;
		}
	}
	return result;
}
