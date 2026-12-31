/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { buildCloudProjectAccessibleText, chooseCloudProjectsHelpArea, describeCloudProjectProposalChangesText, getCloudProjectsNeedsAttentionHelp, CloudProjectsHelpArea, getCloudProjectsAccessibilityHelp } from '../../common/cloudProjectsAccessibility.js';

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
		assert.strictEqual(buildCloudProjectAccessibleText('T', 'x'.repeat(300_000)).length, 200_000);
	});

	test('a proposal comparison reads field by field', () => {
		assert.strictEqual(describeCloudProjectProposalChangesText([{ field: 'prompt', before: 'a', after: undefined }]), 'prompt\nBefore: a\nAfter: unavailable');
	});

	test('the list of projects needing attention has its own help, and the pages mention Alt+F2', () => {
		assert.deepStrictEqual([
			getCloudProjectsNeedsAttentionHelp().includes('Enter'),
			getCloudProjectsAccessibilityHelp('inbox').includes('Alt+F2'),
			getCloudProjectsAccessibilityHelp('settings').includes('Alt+F2'),
		], [true, true, false]);
	});
});
