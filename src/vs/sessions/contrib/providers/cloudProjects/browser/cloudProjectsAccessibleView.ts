/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { AccessibleContentProvider, AccessibleViewProviderId, AccessibleViewType } from '../../../../../platform/accessibility/browser/accessibleView.js';
import { IAccessibleViewImplementation } from '../../../../../platform/accessibility/browser/accessibleViewRegistry.js';
import { AccessibilityVerbositySettingId } from '../../../../../workbench/contrib/accessibility/browser/accessibilityConfiguration.js';
import { findCloudProjectAccessibleText } from './cloudProjectsAccessibleText.js';

/** Alt+F2 for long text in the Cloud Projects pages, read from what the page already holds. */
export class CloudProjectsAccessibleView implements IAccessibleViewImplementation {
	readonly type = AccessibleViewType.View;
	// Above the window-wide Agents chat views. With no `when`, it is asked everywhere, and returns undefined unless focus is in marked text, so the next view answers.
	readonly priority = 125;
	readonly name = 'cloud-projects-view';

	getProvider(): AccessibleContentProvider | undefined {
		const focused = dom.getActiveElement();
		const text = dom.isHTMLElement(focused) ? findCloudProjectAccessibleText(focused) : undefined;
		if (text === undefined) {
			return undefined;
		}
		return new AccessibleContentProvider(
			AccessibleViewProviderId.CloudProjects,
			{ type: AccessibleViewType.View },
			() => text,
			() => dom.isHTMLElement(focused) && focused.isConnected ? focused.focus() : undefined,
			AccessibilityVerbositySettingId.CloudProjects,
		);
	}
}
