/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { buildCloudProjectAccessibleText, chooseCloudProjectsHelpArea, describeCloudProjectProposalChangesText, describeCloudProjectQuestionText, getCloudProjectsNeedsAttentionHelp, CloudProjectsHelpArea, getCloudProjectsAccessibilityHelp } from '../../common/cloudProjectsAccessibility.js';

suite('Cloud Projects accessibility help', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('every surface has its own help that mentions Escape and announcements', () => {
		const areas: CloudProjectsHelpArea[] = ['tree', 'inbox', 'workers', 'overview', 'library', 'automations', 'settings'];
		const texts = areas.map(getCloudProjectsAccessibilityHelp);
		assert.strictEqual(new Set(texts).size, areas.length);
		assert.deepStrictEqual(texts.map(text => text.includes('Escape') && text.includes('announced')), areas.map(() => true));
	});

	test('focus decides the help area', () => {
		assert.deepStrictEqual([
			chooseCloudProjectsHelpArea(true, undefined),
			chooseCloudProjectsHelpArea(false, 'inbox'),
			chooseCloudProjectsHelpArea(false, undefined),
		], ['tree', 'inbox', undefined]);
	});

	test('long text is one paragraph per part, with empty parts left out', () => {
		assert.strictEqual(buildCloudProjectAccessibleText('Title', 'one\nline', undefined, '  ', 'two'), 'Title\n\none\nline\n\ntwo');
	});

	test('cut text ends with a line saying the rest is not shown', () => {
		const text = buildCloudProjectAccessibleText('T', 'x'.repeat(300_000));
		assert.deepStrictEqual([text.startsWith('T\n\nxxx'), text.endsWith('\n\nThe rest of this text is not shown here.'), text.length < 200_100], [true, true, true]);
	});

	test('a proposal comparison reads field by field and says what the page says', () => {
		assert.strictEqual(
			describeCloudProjectProposalChangesText({ comparisonComplete: false, changes: [{ field: 'prompt', before: 'a', after: undefined }, { field: 'name', before: '', after: 'b' }] }),
			'The current automation could not be compared with this proposal, so only the proposed values may be shown.\n\nprompt\nBefore: a\nAfter: (unavailable)\n\nname\nBefore: (none)\nAfter: b');
		assert.strictEqual(describeCloudProjectProposalChangesText({ comparisonComplete: true, changes: [] }), 'No changes to show.');
	});

	test('a question lists its choices', () => {
		assert.deepStrictEqual([
			describeCloudProjectQuestionText({ text: 'Which?', choices: [{ label: 'A' }, { label: 'B' }] }),
			describeCloudProjectQuestionText({ text: 'Which?', multiple: true, choices: [{ label: 'A' }] }),
			describeCloudProjectQuestionText({ text: 'Name?', choices: [] }),
		], ['Which?\nChoices:\n- A\n- B', 'Which?\nChoices (more than one allowed):\n- A', 'Name?']);
	});

	test('the list of projects needing attention has its own help, and the pages mention Alt+F2', () => {
		assert.deepStrictEqual([
			getCloudProjectsNeedsAttentionHelp().includes('Enter'),
			getCloudProjectsAccessibilityHelp('inbox').includes('Alt+F2'),
			getCloudProjectsAccessibilityHelp('settings').includes('Alt+F2'),
		], [true, true, false]);
	});
});
