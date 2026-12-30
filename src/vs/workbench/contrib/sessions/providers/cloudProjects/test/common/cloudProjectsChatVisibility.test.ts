/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProjectMessage } from '../../common/cloudProjects.js';
import { presentCloudProjectsMessages } from '../../common/cloudProjectsChatVisibility.js';

function message(id: string, role: string, text: string, extra: Partial<ICloudProjectMessage> = {}): ICloudProjectMessage {
	return { id, role, text, tools: [], parts: [], images: [], ...extra };
}

/** What the person sees, as `id:text`. */
function shown(messages: readonly ICloudProjectMessage[], isStartOfHistory = true): string[] {
	return presentCloudProjectsMessages(messages, { isStartOfHistory }).map(m => `${m.id}:${m.text}`);
}

suite('Cloud Projects chat visibility', () => {

	ensureNoDisposablesAreLeakedInTestSuite();

	const reply = message('r', 'assistant', 'Reply');
	const noResponse = message('n', 'assistant', 'No response was returned.');

	test('rule 1: quiet and automation messages are not the person\'s', () => {
		assert.deepStrictEqual(shown([
			message('a', 'user', 'quiet', { quiet: true }), reply,
			message('b', 'user', 'automated', { automationRunId: 'run' }), message('c', 'user', 'mine'),
		], false), ['r:Reply', 'c:mine']);
	});

	test('rule 2: the opener of a followup, inbox, worker, notification or agent turn is hidden and its reply kept', () => {
		const sources = ['followup', 'inbox', 'worker', 'system-notification', 'agent-reviewer'];
		const messages = sources.flatMap(source => [message(`u-${source}`, 'user', 'opener', { source }), message(`r-${source}`, 'assistant', 'Reply')]);
		assert.deepStrictEqual(shown(messages, false), sources.map(source => `r-${source}:Reply`));
	});

	test('rule 3: inbox responses and questions are hidden; an inbox reply shows only the person\'s words', () => {
		const envelope = (json: string, close = 'abcdef012345') => `<inbox_reply>\n<untrusted_data_abcdef012345>${json}</untrusted_data_${close}>\n</inbox_reply>`;
		assert.deepStrictEqual(shown([
			message('a', 'user', '<inbox_response>x'),
			message('b', 'user', '<inbox_question>x'),
			message('c', 'user', envelope('{"text":"Ship it"}'), { source: 'inbox' }),
			message('d', 'user', envelope('{"text":"x"}', '000000000000')),
			message('e', 'user', envelope('not json')),
		], false), ['c:Ship it']);
	});

	test('rule 4: without a source, system openers are hidden', () => {
		const messages = [
			'<local_work_ready>x', '<coordinator_reply>x', '<inbox_notice>x', '3 inbox items, delivered in full',
			'<cross_session_message>\nfrom_session_id: abc\nhi', '<cross_workspace_message>\nfrom_session_id: abc\nhi',
		].map((text, i) => message(`h${i}`, 'user', text));
		assert.deepStrictEqual(shown([
			...messages,
			message('p', 'user', '<cross_session_message>\nno sender line'),
			message('q', 'user', '<local_work_ready>x', { source: 'person' }),
		], false), ['p:<cross_session_message>\nno sender line', 'q:<local_work_ready>x']);
	});

	test('rule 5: the setup turn is hidden once the start of history is loaded, and its greeting kept', () => {
		const setup = message('s', 'user', 'Project coordinator v2. You coordinate one person\'s Project.\nMore setup.');
		const joined = message('j', 'user', 'Project coordinator v2. You coordinate one person\'s Project.\n---\nHello there');
		const greeting = message('g', 'assistant', 'Hi!');
		assert.deepStrictEqual({
			hidden: shown([setup, greeting]),
			joined: shown([joined, greeting]),
			notAtStart: shown([setup, greeting], false),
		}, {
			hidden: ['g:Hi!'],
			joined: ['j:Hello there', 'g:Hi!'],
			notAtStart: ['s:Project coordinator v2. You coordinate one person\'s Project.\nMore setup.', 'g:Hi!'],
		});
	});

	test('rule 6: "No response was returned." is dropped after a hidden opener but never from the person\'s own turn', () => {
		assert.deepStrictEqual(shown([
			message('a', 'user', 'opener', { source: 'followup' }), noResponse,
			message('b', 'user', 'a question'), message('n2', 'assistant', 'No response was returned.'),
		], false), ['b:a question', 'n2:No response was returned.']);
	});
});
