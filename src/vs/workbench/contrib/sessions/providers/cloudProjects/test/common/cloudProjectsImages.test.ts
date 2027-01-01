/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { checkCloudProjectsImageTypes, planCloudProjectsImageSize } from '../../common/cloudProjectsImages.js';

suite('Cloud Projects images', () => {

	ensureNoDisposablesAreLeakedInTestSuite();

	test('types and count are checked before anything is uploaded', () => {
		assert.deepStrictEqual({
			ok: checkCloudProjectsImageTypes(['image/png', 'IMAGE/JPEG', 'image/webp'], 4),
			tooMany: checkCloudProjectsImageTypes(['image/png', 'image/png', 'image/png'], 2),
			wrongType: checkCloudProjectsImageTypes(['image/png', 'image/svg+xml'], 4),
			missingType: checkCloudProjectsImageTypes([undefined], 4),
		}, { ok: undefined, tooMany: 'tooMany', wrongType: 'wrongType', missingType: 'wrongType' });
	});

	test('large images are scaled to at most 2,000,000 pixels with their proportions kept', () => {
		const big = planCloudProjectsImageSize(4000, 3000);
		const smaller = planCloudProjectsImageSize(1000, 500, 0.5);
		assert.deepStrictEqual({
			bigFits: big.width * big.height <= 2_000_000,
			bigRatio: Math.abs(big.width / big.height - 4 / 3) < 0.01,
			small: smaller,
			tiny: planCloudProjectsImageSize(1, 1, 0.1),
		}, { bigFits: true, bigRatio: true, small: { width: 500, height: 250 }, tiny: { width: 1, height: 1 } });
	});
});
