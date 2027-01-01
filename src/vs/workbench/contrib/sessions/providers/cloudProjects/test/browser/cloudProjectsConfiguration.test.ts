/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { sessionsListConfigurationProperties } from '../../../../browser/sessionsConfiguration.js';
import { CLOUD_PROJECTS_ENABLED_SETTING, CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING, CLOUD_PROJECTS_USE_MOCK_SETTING } from '../../../../common/cloudProjectsConstants.js';

suite('Cloud Projects configuration', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('is disabled by default and keeps its mock switch out of Settings', () => {
		assert.strictEqual(sessionsListConfigurationProperties[CLOUD_PROJECTS_ENABLED_SETTING].default, false);
		assert.strictEqual(sessionsListConfigurationProperties[CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING].default, false);
		assert.strictEqual(sessionsListConfigurationProperties[CLOUD_PROJECTS_USE_MOCK_SETTING].included, false);
	});
});
