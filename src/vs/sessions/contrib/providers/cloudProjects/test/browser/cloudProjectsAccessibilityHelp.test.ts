/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../base/test/common/utils.js';
import { ServicesAccessor } from '../../../../../../platform/instantiation/common/instantiation.js';
import { IEditorService } from '../../../../../../workbench/services/editor/common/editorService.js';
import { SessionsChatAccessibilityHelp } from '../../../../chat/browser/sessionsChatAccessibilityHelp.js';
import { CloudProjectsAccessibilityHelp } from '../../browser/cloudProjectsAccessibilityHelp.js';

suite('CloudProjectsAccessibilityHelp', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('is tried before the Agents chat help and falls through when focus is elsewhere', () => {
		const help = new CloudProjectsAccessibilityHelp();
		const accessor: ServicesAccessor = { get: () => ({ activeEditorPane: undefined } as unknown as IEditorService) } as ServicesAccessor;
		assert.deepStrictEqual({
			aboveChat: help.priority > new SessionsChatAccessibilityHelp().priority,
			provider: help.getProvider(accessor),
		}, { aboveChat: true, provider: undefined });
	});
});
