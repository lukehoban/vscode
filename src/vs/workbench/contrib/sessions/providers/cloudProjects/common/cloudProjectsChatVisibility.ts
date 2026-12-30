/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { ICloudProjectMessage } from './cloudProjects.js';

/*
 * A message with the role "user" was not necessarily written by the person: the service also uses it for
 * automation runs, follow-ups, inbox traffic and messages between sessions. These rules decide which of
 * those the person should see. The marker formats come from the service's existing clients; when a message doesn't
 * fit a known shape exactly it is shown unchanged. All message text is untrusted and is never executed or logged.
 */

const noResponseText = 'No response was returned.';
const personSources = new Set(['person', 'user']);
const quietOpeners = ['<local_work_ready>', '<coordinator_reply>', '<inbox_notice>'];
const inboxDelivery = /^\d+ inbox items?, delivered in full/u;
const crossSessionOpener = /^<(?:cross_session_message|cross_workspace_message)>/u;
const fromSessionLine = /^from_session_id:/mu;
const setupMarker = /^\s*Project coordinator v[0-9]+\.\s+You coordinate one person's Project\b/u;
const setupNote = 'The person\'s first message follows this setup in the same turn. Answer it in this reply, following everything above; where the setup speaks of your reply to their first message, that is this reply. Their message:';
const setupSeparator = `\n\n${setupNote}\n\n`;
const onboardingOnly = /^\s*<github_app_project_onboarding>[\s\S]*<\/github_app_project_onboarding>\s*$/u;
const noGreeting = /^(?:ready$|The turn (?:ended|was cancelled|stopped))/iu;
const envelopeTags = ['inbox_response', 'inbox_question', 'inbox_reply'] as const;
const itemLine = /^item: [0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/mu;

type EnvelopeResult = { readonly kind: 'none' } | { readonly kind: 'unreadable' } | { readonly kind: 'hidden' } | { readonly kind: 'reply'; readonly text: string };

/** Reads an inbox envelope: the tag, header lines, then a data block closed with the same 12-digit hex id. */
function readEnvelope(text: string): EnvelopeResult {
	const tag = envelopeTags.find(candidate => text.startsWith(`<${candidate}>\n`));
	if (!tag) {
		return { kind: 'none' };
	}
	const match = new RegExp(`^<${tag}>\\n(?<head>[\\s\\S]*?)<untrusted_data_(?<id>[0-9a-f]{12})(?: kind="untrusted")?>(?<data>[\\s\\S]*?)</untrusted_data_\\k<id>>\\s*(?:</${tag}>\\s*)?$`, 'u').exec(text);
	if (!match?.groups || !itemLine.test(match.groups.head)) {
		return { kind: 'none' };
	}
	if (tag !== 'inbox_reply') {
		return { kind: 'hidden' };
	}
	const reply = parseReply(match.groups.data);
	return reply === undefined ? { kind: 'unreadable' } : { kind: 'reply', text: reply };
}

function parseReply(data: string): string | undefined {
	try {
		const parsed: unknown = JSON.parse(data);
		const reply = typeof parsed === 'object' && parsed !== null ? (parsed as { reply?: unknown }).reply : undefined;
		return typeof reply === 'string' && reply ? reply : undefined;
	} catch {
		return undefined;
	}
}

/**
 * The person's own words inside an `<inbox_reply>` envelope (its JSON `reply` field, undecoded beyond JSON),
 * or `undefined` when the envelope doesn't read exactly.
 */
export function parseCloudProjectsInboxReply(text: string): string | undefined {
	const envelope = readEnvelope(text);
	return envelope.kind === 'reply' ? envelope.text : undefined;
}

type Classified = { readonly kind: 'show'; readonly message: ICloudProjectMessage } | { readonly kind: 'hide' } | { readonly kind: 'hideOpener' };

function classifyUserMessage(message: ICloudProjectMessage): Classified {
	// A shortened message can't be read as an envelope or wake until its full body is loaded.
	const readable = !message.content && !message.automationRunId;
	const text = message.text;
	const source = message.source ?? '';
	if (readable) {
		const envelope = readEnvelope(text);
		switch (envelope.kind) {
			case 'reply':
				return { kind: 'show', message: { ...message, text: envelope.text } };
			case 'hidden':
				return { kind: 'hide' };
			case 'unreadable':
				return personSources.has(source) ? { kind: 'show', message } : { kind: 'hide' };
		}
	}
	if (message.quiet) {
		return { kind: 'hide' };
	}
	if (source && !personSources.has(source)) {
		return { kind: 'hideOpener' };
	}
	if (readable && !source) {
		const trimmed = text.trimStart();
		if (quietOpeners.some(opener => trimmed.startsWith(opener)) || inboxDelivery.test(trimmed)
			|| crossSessionOpener.test(trimmed) && fromSessionLine.test(trimmed)) {
			return { kind: 'hideOpener' };
		}
	}
	return { kind: 'show', message };
}

/** The setup turn's joined first message: `undefined` when this is not a setup turn, `''` when no message was joined. */
function splitSetup(message: ICloudProjectMessage): string | undefined {
	if (!setupMarker.test(message.text)) {
		return undefined;
	}
	// A shortened setup that could not be restored still begins with the marker, and its text must never show.
	if (message.content) {
		return '';
	}
	const index = message.text.indexOf(setupSeparator);
	const joined = index < 0 ? '' : message.text.slice(index + setupSeparator.length);
	return !joined.trim() || onboardingOnly.test(joined) ? '' : joined;
}

/** The coordinator's greeting: the prose after the last tool call of the turn, without reasoning. */
function greetingOf(turn: readonly ICloudProjectMessage[]): ICloudProjectMessage | undefined {
	if (turn.some(message => message.parts.some(part => part.kind === 'error'))) {
		return undefined;
	}
	let lastWithText: ICloudProjectMessage | undefined;
	const pieces: string[] = [];
	for (const message of turn) {
		if (message.parts.length) {
			for (const part of message.parts) {
				if (part.kind === 'tool') {
					pieces.length = 0;
				} else if (part.kind === 'text' && part.text) {
					pieces.push(part.text);
					lastWithText = message;
				}
			}
		} else if (message.tools.length) {
			pieces.length = 0;
		} else if (message.text) {
			pieces.push(message.text);
			lastWithText = message;
		}
	}
	const text = pieces.join('');
	if (!lastWithText || !text.trim() || noGreeting.test(text.trim())) {
		return undefined;
	}
	return { ...lastWithText, text, parts: [], tools: [], images: [] };
}

/**
 * Removes what the person did not write from the transcript and keeps the replies. The setup turn is only
 * recognized when the start of the whole history is loaded (`history.before` is null).
 */
export function presentCloudProjectsMessages(messages: readonly ICloudProjectMessage[], options: { readonly isStartOfHistory: boolean }): readonly ICloudProjectMessage[] {
	const result: ICloudProjectMessage[] = [];
	let seenUser = false;
	let openerHidden = false;
	for (let i = 0; i < messages.length; i++) {
		const message = messages[i];
		if (message.role !== 'user') {
			if (message.quiet || openerHidden && message.text.trim() === noResponseText) {
				continue;
			}
			result.push(message);
			continue;
		}
		const isFirstUser = !seenUser;
		seenUser = true;
		openerHidden = false;
		if (isFirstUser && options.isStartOfHistory) {
			const joined = splitSetup(message);
			if (joined === '') {
				let end = i + 1;
				while (end < messages.length && messages[end].role !== 'user') {
					end++;
				}
				const greeting = greetingOf(messages.slice(i + 1, end));
				if (greeting) {
					result.push(greeting);
				}
				i = end - 1;
				continue;
			}
			if (joined) {
				// The joined text is the person's own message, whatever source the combined turn carries.
				result.push({ ...message, text: joined });
				continue;
			}
		}
		const classified = classifyUserMessage(message);
		openerHidden = classified.kind === 'hideOpener';
		if (classified.kind === 'show') {
			result.push(classified.message);
		}
	}
	return result;
}
