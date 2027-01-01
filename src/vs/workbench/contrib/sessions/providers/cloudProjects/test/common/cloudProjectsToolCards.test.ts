/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { ICloudProjectMessage, ICloudProjectToolCall } from '../../common/cloudProjects.js';
import { groupCloudProjectMessagesIntoTurns, neutralizeExternalCloudProjectImages } from '../../common/cloudProjectsChat.js';
import { createCloudProjectsToolPart, describeCloudProjectsToolName } from '../../common/cloudProjectsChatHistory.js';
import { CloudProjectsRefusalAutonomy } from '../../common/cloudProjectsAutonomy.js';
import { classifyCloudProjectsTool, parseCloudProjectsRefusal } from '../../common/cloudProjectsToolCards.js';

function tool(name: string, output: string | undefined, extra: Partial<ICloudProjectToolCall> = {}): ICloudProjectToolCall {
	return { id: `${name}-${output?.length}`, name, status: 'completed', output, ...extra };
}

suite('Cloud Projects tool cards', () => {

	ensureNoDisposablesAreLeakedInTestSuite();

	test('an unknown tool reads as plain words', () => {
		const part = createCloudProjectsToolPart(tool('delegate_review', undefined));
		assert.deepStrictEqual({
			names: ['delegate_review', 'delegateReview', 'read-file', 'x'].map(describeCloudProjectsToolName),
			message: part.kind === 'toolInvocationSerialized' && typeof part.pastTenseMessage !== 'string' ? part.pastTenseMessage?.value.replace(/&nbsp;/gu, ' ') : undefined,
			toolId: part.kind === 'toolInvocationSerialized' ? part.toolId : undefined,
		}, { names: ['Delegate review', 'Delegate review', 'Read file', 'X'], message: 'Delegate review', toolId: 'delegate_review' });
	});

	test('each lane of a team card has a Review link and the card has no Apply or Apply all', () => {
		const part = createCloudProjectsToolPart(tool('factory_kit_propose', JSON.stringify({ kit: 'Web', lanes: [{ name: 'a', title: 'A', proposalId: 'p1' }, { name: 'b', proposalId: 'p2' }] })), { coordinatorSessionId: 'coord' });
		const value = part.kind === 'markdownContent' ? part.content.value : '';
		assert.deepStrictEqual({
			reviews: value.match(/command:cloudProjects\.chat\.reviewProposal\?[^)]*/gu)?.map(link => decodeURIComponent(link.split('?')[1])),
			apply: /apply/iu.test(value),
		}, { reviews: ['["coord","p1"]', '["coord","p2"]'], apply: false });
	});

	test('the refusal notice goes away only when a read shows the level rose since the refusal', () => {
		const tracker = new CloudProjectsRefusalAutonomy();
		const steps: boolean[] = [];
		const step = (refusal: string | undefined, level: string | undefined) => {
			tracker.observe(refusal, level);
			steps.push(tracker.raised);
		};
		step('r1', 'L2'); // the level at the refusal
		step('r1', 'L2'); // unchanged
		step('r1', undefined); // failed read keeps the notice
		step('r1', 'L3'); // raised
		step('r1', 'L1'); // lowered again
		step('r2', 'L3'); // a new refusal starts from the level read then
		step('r2', 'L3');
		step('r2', 'bogus'); // unknown levels are never higher
		assert.deepStrictEqual(steps, [false, false, false, true, false, false, false, false]);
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
			noLanes: classifyCloudProjectsTool(tool('factory_kit_propose', '{"kit":"Web","lanes":[{"name":"no id"}]}')).kind,
			malformed: classifyCloudProjectsTool(tool('factory_kit_propose', 'nope')).kind,
		}, { kind: 'kit', kit: 'Web', count: 32, first: { name: 'n0', title: 'T0', proposalId: 'p0' }, running: 'ordinary', noLanes: 'ordinary', malformed: 'ordinary' });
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
