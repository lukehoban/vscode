/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { AccessibleContentProvider, AccessibleViewProviderId, AccessibleViewType } from '../../../../../platform/accessibility/browser/accessibleView.js';
import { IAccessibleViewImplementation } from '../../../../../platform/accessibility/browser/accessibleViewRegistry.js';
import { RawContextKey } from '../../../../../platform/contextkey/common/contextkey.js';
import { AccessibilityVerbositySettingId } from '../../../../../workbench/contrib/accessibility/browser/accessibilityConfiguration.js';
import { getCloudProjectsNeedsAttentionHelp } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAccessibility.js';
import * as dom from '../../../../../base/browser/dom.js';

/** True while the list of projects that need attention is open. */
export const CloudProjectsNeedsAttentionOpenContext = new RawContextKey<boolean>('cloudProjectsNeedsAttentionOpen', false);

/** Alt+F1 help for the list of projects that need attention. */
export class CloudProjectsNeedsAttentionAccessibilityHelp implements IAccessibleViewImplementation {
	readonly type = AccessibleViewType.Help;
	readonly priority = 125;
	readonly name = 'cloud-projects-needs-attention-help';
	readonly when = CloudProjectsNeedsAttentionOpenContext;

	getProvider(): AccessibleContentProvider {
		const focused = dom.getActiveElement();
		return new AccessibleContentProvider(
			AccessibleViewProviderId.CloudProjects,
			{ type: AccessibleViewType.Help },
			() => getCloudProjectsNeedsAttentionHelp(),
			() => dom.isHTMLElement(focused) && focused.isConnected ? focused.focus() : undefined,
			AccessibilityVerbositySettingId.CloudProjects,
		);
	}
}
