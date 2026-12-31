/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { AccessibleContentProvider, AccessibleViewProviderId, AccessibleViewType } from '../../../../../platform/accessibility/browser/accessibleView.js';
import { IAccessibleViewImplementation } from '../../../../../platform/accessibility/browser/accessibleViewRegistry.js';
import { RawContextKey } from '../../../../../platform/contextkey/common/contextkey.js';
import { AccessibilityVerbositySettingId } from '../../../../../workbench/contrib/accessibility/browser/accessibilityConfiguration.js';
import { getCloudProjectsNeedsAttentionHelp } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAccessibility.js';
import { ServicesAccessor } from '../../../../../platform/instantiation/common/instantiation.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import * as dom from '../../../../../base/browser/dom.js';

/** True while the list of projects that need attention is open. */
export const CloudProjectsNeedsAttentionOpenContext = new RawContextKey<boolean>('cloudProjectsNeedsAttentionOpen', false);

let focusBeforeList: HTMLElement | undefined;

/** Remembers what had focus before the list opened, where focus goes if the list is gone when its help closes. */
export function setCloudProjectsNeedsAttentionReturnFocus(element: HTMLElement | undefined): void {
	focusBeforeList = element;
}

/** Alt+F1 help for the list of projects that need attention. */
export class CloudProjectsNeedsAttentionAccessibilityHelp implements IAccessibleViewImplementation {
	readonly type = AccessibleViewType.Help;
	readonly priority = 125;
	readonly name = 'cloud-projects-needs-attention-help';
	readonly when = CloudProjectsNeedsAttentionOpenContext;

	getProvider(accessor: ServicesAccessor): AccessibleContentProvider | undefined {
		const focused = dom.getActiveElement();
		// Other help answers when focus is not in the list.
		if (!dom.isHTMLElement(focused) || !dom.findParentWithClass(focused, 'quick-input-widget')) {
			return undefined;
		}
		const editorService = accessor.get(IEditorService);
		return new AccessibleContentProvider(
			AccessibleViewProviderId.CloudProjects,
			{ type: AccessibleViewType.Help },
			() => getCloudProjectsNeedsAttentionHelp(),
			() => {
				// The list closes when it loses focus, unless a screen reader is in use; then focus goes back to where it was before the list.
				if (focused.isConnected && focused.offsetParent !== null) {
					focused.focus();
				} else if (focusBeforeList?.isConnected) {
					focusBeforeList.focus();
				} else {
					editorService.activeEditorPane?.focus();
				}
			},
			AccessibilityVerbositySettingId.CloudProjects,
		);
	}
}
