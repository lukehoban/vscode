/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { ServicesAccessor } from '../../../../../platform/instantiation/common/instantiation.js';
import { AccessibleContentProvider, AccessibleViewProviderId, AccessibleViewType } from '../../../../../platform/accessibility/browser/accessibleView.js';
import { IAccessibleViewImplementation } from '../../../../../platform/accessibility/browser/accessibleViewRegistry.js';
import { AccessibilityVerbositySettingId } from '../../../../../workbench/contrib/accessibility/browser/accessibilityConfiguration.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { findCloudProjectAccessibleText, findCloudProjectFocusTarget } from './cloudProjectsAccessibleText.js';

/** Alt+F2 for long text in the Cloud Projects pages, read from what the page already holds. */
export class CloudProjectsAccessibleView implements IAccessibleViewImplementation {
	readonly type = AccessibleViewType.View;
	// Above the window-wide Agents chat views. With no `when`, it is asked everywhere, and returns undefined unless focus is in marked text, so the next view answers.
	readonly priority = 125;
	readonly name = 'cloud-projects-view';

	getProvider(accessor: ServicesAccessor): AccessibleContentProvider | undefined {
		const focused = dom.getActiveElement();
		const found = dom.isHTMLElement(focused) ? findCloudProjectAccessibleText(focused) : undefined;
		if (!dom.isHTMLElement(focused) || !found) {
			return undefined;
		}
		const editorService = accessor.get(IEditorService);
		const page = dom.findParentWithClass(focused, 'editor-instance');
		return new AccessibleContentProvider(
			AccessibleViewProviderId.CloudProjects,
			{ type: AccessibleViewType.View },
			() => found.text,
			() => {
				// The page redraws on a timer, so the item may have been replaced; if it is gone, the page itself gets focus.
				const target = findCloudProjectFocusTarget(focused, found.element, page && page.isConnected ? page : undefined);
				if (target) {
					target.focus();
				} else {
					editorService.activeEditorPane?.focus();
				}
			},
			AccessibilityVerbositySettingId.CloudProjects,
		);
	}
}
