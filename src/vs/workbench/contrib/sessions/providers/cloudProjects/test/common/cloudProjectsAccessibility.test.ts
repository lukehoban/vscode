/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { chooseCloudProjectsHelpArea, CloudProjectsHelpArea, getCloudProjectsAccessibilityHelp } from '../../common/cloudProjectsAccessibility.js';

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
});
