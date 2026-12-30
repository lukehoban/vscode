/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProjectMessage, ICloudProjectToolCall } from '../../common/cloudProjects.js';
import { groupCloudProjectMessagesIntoTurns, neutralizeExternalCloudProjectImages } from '../../common/cloudProjectsChat.js';
import { createCloudProjectsToolPart } from '../../common/cloudProjectsChatHistory.js';
import { classifyCloudProjectsTool, parseCloudProjectsRefusal } from '../../common/cloudProjectsToolCards.js';

function tool(name: string, output: string | undefined, extra: Partial<ICloudProjectToolCall> = {}): ICloudProjectToolCall {
	return { id: `${name}-${output?.length}`, name, status: 'completed', output, ...extra };
}

suite('Cloud Projects tool cards', () => {

	ensureNoDisposablesAreLeakedInTestSuite();

	test('each lane of a team card has a Review link and the card has no Apply or Apply all', () => {
		const part = createCloudProjectsToolPart(tool('factory_kit_propose', JSON.stringify({ kit: 'Web', lanes: [{ name: 'a', title: 'A', proposalId: 'p1' }, { name: 'b', proposalId: 'p2' }] })), { coordinatorSessionId: 'coord' });
		const value = part.kind === 'markdownContent' ? part.content.value : '';
		assert.deepStrictEqual({
			reviews: value.match(/command:cloudProjects\.chat\.reviewProposal\?[^)]*/gu)?.map(link => decodeURIComponent(link.split('?')[1])),
			apply: /apply/iu.test(value),
		}, { reviews: ['["coord","p1"]', '["coord","p2"]'], apply: false });
	});

	test('a finished kit proposal becomes a team card of at most 32 lanes', () => {
		const lanes = Array.from({ length: 40 }, (_, i) => ({ name: `n${i}`, title: `T${i}`, proposalId: `p${i}` }));
		const card = classifyCloudProjectsTool(tool('factory_kit_propose', JSON.stringify({ kit: 'Web', lanes: [{ name: 'no id' }, ...lanes] })));
		assert.deepStrictEqual({
			kind: card.kind,
			kit: card.kind === 'kit' ? card.kitName : undefined,
			count: card.kind === 'kit' ? card.lanes.length : undefined,
			first: card.kind === 'kit' ? card.lanes[0] : undefined,
			running: classifyCloudProjectsTool(tool('factory_kit_propose', '{"kit":"Web","lanes":[]}', { status: 'running' })).kind,
			malformed: classifyCloudProjectsTool(tool('factory_kit_propose', 'nope')).kind,
		}, { kind: 'kit', kit: 'Web', count: 32, first: { name: 'n0', title: 'T0', proposalId: 'p0' }, running: 'ordinary', malformed: 'ordinary' });
	});

	test('memory reads are hidden and a memory update is told once per turn', () => {
		const message: ICloudProjectMessage = {
			id: 'm', role: 'assistant', text: '', images: [], parts: [],
			tools: [tool('project_memory_get', '{}'), tool('project_memory_set', 'a'), tool('project_memory_set', 'bb'), tool('project_memory_set', 'x', { status: 'failed', error: 'no' })],
		};
		const turns = groupCloudProjectMessagesIntoTurns([message], false);
		assert.deepStrictEqual(turns[0].response.map(part => part.kind === 'tool' ? `${part.tool.name}:${part.tool.output}` : part.kind), ['project_memory_set:a', 'project_memory_set:x']);
	});

	test('only a delivered message with a session becomes a messaged-session card', () => {
		assert.deepStrictEqual([
			classifyCloudProjectsTool(tool('send_message', '{"status":"delivered","sessionId":"s1","text":"secret"}')),
			classifyCloudProjectsTool(tool('send_message', '{"status":"queued","sessionId":"s1"}')),
			classifyCloudProjectsTool(tool('send_message', '{"status":"delivered"}')),
		], [{ kind: 'messagedSession', sessionId: 's1' }, { kind: 'ordinary' }, { kind: 'ordinary' }]);
	});

	test('autonomy refusals are recognized from the output or error', () => {
		assert.deepStrictEqual([
			parseCloudProjectsRefusal(tool('x', '{"error":"settings_raise_requires_person"}')),
			parseCloudProjectsRefusal(tool('x', undefined, { error: 'merge_requires_approval' })),
			parseCloudProjectsRefusal(tool('x', '{"error":"other"}')),
		], ['autonomy', 'merge', undefined]);
	});

	test('images load only from GitHub hosts over https', () => {
		const describe = (alt: string, host: string) => `[${alt}@${host}]`;
		const neutralize = (url: string) => neutralizeExternalCloudProjectImages(`![a](${url})`, describe, alt => `[${alt}]`);
		assert.deepStrictEqual([
			'https://github.com/x.png', 'https://user-images.githubusercontent.com/x.png', 'https://github.githubassets.com/x.png',
		].map(neutralize), ['![a](https://github.com/x.png)', '![a](https://user-images.githubusercontent.com/x.png)', '![a](https://github.githubassets.com/x.png)']);
		assert.deepStrictEqual([
			'http://github.com/x.png', 'https://evilgithub.com/x.png', 'https://github.com.evil.example/x.png', 'https://github.com@evil.example/x.png',
		].map(neutralize), ['[a@github.com]', '[a@evilgithub.com]', '[a@github.com.evil.example]', '[a@evil.example]']);
	});
});
