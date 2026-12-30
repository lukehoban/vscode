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

	const noResponse = message('n', 'assistant', 'No response was returned.');

	const uuid = '123e4567-e89b-12d3-a456-426614174000';
	const envelope = (tag: string, data: string, close = 'abcdef012345') => `<${tag}>\nitem: ${uuid}\nkind: note\n<untrusted_data_abcdef012345 kind="untrusted">${data}</untrusted_data_${close}>`;
	const setupText = 'Project coordinator v2.\n  You coordinate one person\'s Project.\nMore setup.';
	const note = 'The person\'s first message follows this setup in the same turn. Answer it in this reply, following everything above; where the setup speaks of your reply to their first message, that is this reply. Their message:';

	test('automationRunId alone hides nothing and stops envelope and wake reading', () => {
		assert.deepStrictEqual(shown([
			message('a', 'user', 'automated', { automationRunId: 'run' }),
			message('b', 'user', '<local_work_ready>x', { automationRunId: 'run' }),
			message('c', 'user', envelope('inbox_response', '{}'), { automationRunId: 'run' }),
		], false), ['a:automated', 'b:<local_work_ready>x', `c:${envelope('inbox_response', '{}')}`]);
	});

	test('inbox reply shows the JSON reply field untrimmed and undecoded', () => {
		assert.deepStrictEqual(shown([
			message('a', 'user', envelope('inbox_reply', '{"reply":"  Ship &amp; go \\n"}'), { source: 'inbox' }),
			message('b', 'user', envelope('inbox_reply', '{"text":"x"}')),
		], false), ['a:  Ship &amp; go \n']);
	});

	test('a joined first message is split before any hide rule, including source', () => {
		const joined = message('j', 'user', `${setupText}\n\n${note}\n\n  Hello\n\n${note}\n\nagain `, { source: 'followup' });
		assert.deepStrictEqual(shown([joined, message('g', 'assistant', 'Hi')]), ['j:  Hello\n\n' + note + '\n\nagain ', 'g:Hi']);
		assert.deepStrictEqual(shown([message('j', 'user', `${setupText}\n\n${note}\n\n  Hello `), message('g', 'assistant', 'Hi')]), ['j:  Hello ', 'g:Hi']);
		assert.deepStrictEqual(shown([message('j', 'user', `${setupText}\n\n${note}\n\n<github_app_project_onboarding>x</github_app_project_onboarding>`), message('g', 'assistant', 'Hi')]), ['g:Hi']);
	});

	test('without a joined message only the greeting after the last tool call stays', () => {
		const tool = { id: 't', name: 'x', status: 'completed' };
		const turn = message('a', 'assistant', 'thinking Hi!', {
			tools: [tool],
			parts: [{ kind: 'reasoning', text: 'hmm' }, { kind: 'text', text: 'before' }, { kind: 'tool', toolId: 't' }, { kind: 'text', text: 'Hi!' }],
		});
		assert.deepStrictEqual({
			greeting: shown([message('s', 'user', setupText), turn, message('u', 'user', 'mine')]),
			ready: shown([message('s', 'user', setupText), message('r', 'assistant', ' Ready')]),
			cancelled: shown([message('s', 'user', setupText), message('r', 'assistant', 'The turn was cancelled.')]),
			errored: shown([message('s', 'user', setupText), message('r', 'assistant', 'Hi', { parts: [{ kind: 'error', text: 'e' }] })]),
			notAtStart: shown([message('s', 'user', setupText)], false),
		}, {
			greeting: ['a:Hi!', 'u:mine'],
			ready: [],
			cancelled: [],
			errored: [],
			notAtStart: [`s:${setupText}`],
		});
	});

	test('a shortened setup message that could not be restored is hidden with its greeting kept; other shortened messages stay', () => {
		const content = { cursor: 'c', bytes: 9, digest: 'd' };
		assert.deepStrictEqual({
			setup: shown([message('s', 'user', setupText, { content }), message('g', 'assistant', 'Hi')]),
			other: shown([message('o', 'user', 'plain start', { content }), message('g', 'assistant', 'Hi')]),
			notAtStart: shown([message('s', 'user', setupText, { content })], false),
		}, { setup: ['g:Hi'], other: ['o:plain start', 'g:Hi'], notAtStart: [`s:${setupText}`] });
	});

	test('rule order: quiet hides any role and source hides unless person or user', () => {
		assert.deepStrictEqual(shown([
			message('a', 'user', 'x', { quiet: true, source: 'person' }), message('b', 'assistant', 'quiet reply', { quiet: true }),
			message('c', 'user', 'p', { source: 'person' }), message('d', 'user', 'u', { source: 'user' }), message('e', 'user', 'none', { source: '' }),
			message('f', 'user', 'other', { source: 'something' }),
			message('g', 'user', '<local_work_ready>', { source: 'person' }),
		], false), ['c:p', 'd:u', 'e:none', 'g:<local_work_ready>']);
	});

	test('envelopes: unreadable ones show for a person and hide otherwise; other text is unchanged', () => {
		const bad = envelope('inbox_reply', 'not json');
		const wrongShape = '<inbox_response>\nno item line';
		assert.deepStrictEqual(shown([
			message('a', 'user', bad, { source: 'person' }),
			message('b', 'user', bad, { source: 'inbox' }),
			message('c', 'user', bad),
			message('d', 'user', wrongShape),
			message('e', 'user', envelope('inbox_response', '{}')),
			message('f', 'user', envelope('inbox_question', '{}', '000000000000')),
		], false), [`a:${bad}`, `d:${wrongShape}`, `f:${envelope('inbox_question', '{}', '000000000000')}`]);
	});

	test('wake openers without a source are hidden', () => {
		const messages = [
			'<local_work_ready>x', '<coordinator_reply>x', '<inbox_notice>x', '3 inbox items, delivered in full',
			'<cross_session_message>\nfrom_session_id: abc\nhi', '<cross_workspace_message>\nfrom_session_id: abc\nhi',
		].map((text, i) => message(`h${i}`, 'user', text));
		assert.deepStrictEqual(shown([...messages, message('p', 'user', '<cross_session_message>\nno sender line')], false), ['p:<cross_session_message>\nno sender line']);
	});

	test('a shortened message with an envelope or wake tag is shown as ordinary until read in full', () => {
		const content = { cursor: 'c', bytes: 9, digest: 'd' };
		assert.deepStrictEqual(shown([message('a', 'user', '<local_work_ready>x', { content }), message('b', 'user', envelope('inbox_response', '{}'), { content })], false),
			['a:<local_work_ready>x', `b:${envelope('inbox_response', '{}')}`]);
	});

	test('"No response was returned." is dropped after a hidden opener but never from the person\'s own turn', () => {
		assert.deepStrictEqual(shown([
			message('a', 'user', 'opener', { source: 'followup' }), noResponse,
			message('b', 'user', 'a question'), message('n2', 'assistant', 'No response was returned.'),
		], false), ['b:a question', 'n2:No response was returned.']);
	});

	test('a data block cut off before any closing line is hidden unless a person sent it or it holds Unicode line breaks', () => {
		const open = (tag: string, data: string) => `<${tag}>\nitem: ${uuid}\nkind: note\n<untrusted_data_abcdef012345 kind="untrusted">${data}`;
		const cut = (tag: string) => open(tag, '{"reply":"par');
		assert.deepStrictEqual(shown([
			message('a', 'user', cut('inbox_reply'), { source: 'inbox' }),
			message('b', 'user', cut('inbox_response')),
			message('c', 'user', cut('inbox_question')),
			message('d', 'user', cut('inbox_reply'), { source: 'person' }),
			message('e', 'user', open('inbox_reply', '{"reply":"a\u2028b')),
			message('f', 'user', open('inbox_reply', '{"reply":"a\u0085b')),
			message('g', 'user', open('inbox_reply', '{"reply":"a\u2029b')),
			message('h', 'user', `${cut('inbox_reply')}\n</untrusted_data_000000000000>`),
			message('i', 'user', `${envelope('inbox_response', '{}')}\ntrailing`),
		], false).map(line => line.split(':')[0]), ['d', 'e', 'f', 'g', 'h', 'i']);
	});

	test('a message from another agent session is ordinary, but a quiet one is still hidden', () => {
		const source = 'agent-copilot-session:abc';
		assert.deepStrictEqual(shown([
			message('a', 'user', envelope('inbox_response', '{}'), { source }),
			message('b', 'user', '<local_work_ready>x', { source }),
			message('c', 'user', 'quiet', { source, quiet: true }),
			message('d', 'user', envelope('inbox_response', '{}'), { source: 'agent-copilot-sessions' }),
		], false), [`a:${envelope('inbox_response', '{}')}`, 'b:<local_work_ready>x']);
	});

	test('the person\'s own first message is shown even when it starts with the setup text', () => {
		assert.deepStrictEqual({
			person: shown([message('s', 'user', setupText, { source: 'person' }), message('g', 'assistant', 'Hi')]),
			user: shown([message('s', 'user', setupText, { source: 'user' })]),
			shortened: shown([message('s', 'user', setupText, { source: 'person', content: { cursor: 'c', bytes: 9, digest: 'd' } })]),
			other: shown([message('s', 'user', setupText, { source: 'followup' }), message('g', 'assistant', 'Hi')]),
		}, { person: [`s:${setupText}`, 'g:Hi'], user: [`s:${setupText}`], shortened: [`s:${setupText}`], other: ['g:Hi'] });
	});
});
