/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { AccessibleContentProvider, AccessibleViewProviderId, AccessibleViewType } from '../../../../../platform/accessibility/browser/accessibleView.js';
import { IAccessibleViewImplementation } from '../../../../../platform/accessibility/browser/accessibleViewRegistry.js';
import { IConfigurationService } from '../../../../../platform/configuration/common/configuration.js';
import { ContextKeyExpr } from '../../../../../platform/contextkey/common/contextkey.js';
import { ServicesAccessor } from '../../../../../platform/instantiation/common/instantiation.js';
import { ActiveEditorContext, FocusedViewContext } from '../../../../../workbench/common/contextkeys.js';
import { AccessibilityVerbositySettingId } from '../../../../../workbench/contrib/accessibility/browser/accessibilityConfiguration.js';
import { CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { chooseCloudProjectsHelpArea, CloudProjectsHelpArea, getCloudProjectsAccessibilityHelp } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAccessibility.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { CloudProjectAutomationsEditor } from './cloudProjectAutomationsEditor.js';
import { CloudProjectInboxEditor } from './cloudProjectInboxEditor.js';
import { CloudProjectLibraryEditor } from './cloudProjectLibraryEditor.js';
import { CloudProjectOverviewEditor } from './cloudProjectOverviewEditor.js';
import { CloudProjectSettingsEditor } from './cloudProjectSettingsEditor.js';
import { CloudProjectWorkersEditor } from './cloudProjectWorkersEditor.js';
import { CLOUD_PROJECTS_VIEW_ID } from './cloudProjectsView.js';

const editorAreas = new Map<string, CloudProjectsHelpArea>([
	[CloudProjectInboxEditor.ID, 'inbox'],
	[CloudProjectWorkersEditor.ID, 'workers'],
	[CloudProjectOverviewEditor.ID, 'overview'],
	[CloudProjectLibraryEditor.ID, 'library'],
	[CloudProjectAutomationsEditor.ID, 'automations'],
	[CloudProjectSettingsEditor.ID, 'settings'],
]);

/** Alt+F1 help for the Cloud Projects tree and its pages. */
export class CloudProjectsAccessibilityHelp implements IAccessibleViewImplementation {
	readonly type = AccessibleViewType.Help;
	// Above the window-wide Agents chat help (120), which answers everywhere; getProvider returns undefined outside Cloud Projects focus so that help still shows in a chat.
	readonly priority = 125;
	readonly name = 'cloud-projects-help';
	readonly when = ContextKeyExpr.or(
		FocusedViewContext.isEqualTo(CLOUD_PROJECTS_VIEW_ID),
		...[...editorAreas.keys()].map(id => ActiveEditorContext.isEqualTo(id)),
	);

	getProvider(accessor: ServicesAccessor): AccessibleContentProvider | undefined {
		const editor = accessor.get(IEditorService).activeEditorPane;
		const focused = dom.getActiveElement();
		const focusInTree = dom.isHTMLElement(focused) && !!dom.findParentWithClass(focused, 'cloud-projects-view');
		// The focused group is the active group, so its pane is the one that holds focus when focus is inside an editor.
		const focusInEditor = dom.isHTMLElement(focused) && !!dom.findParentWithClass(focused, 'editor-instance');
		const pageArea = editor && focusInEditor ? editorAreas.get(editor.getId()) : undefined;
		const chosen = chooseCloudProjectsHelpArea(focusInTree, pageArea);
		const area = chosen === 'tree' && accessor.get(IConfigurationService).getValue<boolean>(CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING) ? 'list' : chosen;
		// Returning undefined lets the next help implementation answer; see AccesibleViewContributions.
		if (!area) {
			return undefined;
		}
		return new AccessibleContentProvider(
			AccessibleViewProviderId.CloudProjects,
			{ type: AccessibleViewType.Help },
			() => getCloudProjectsAccessibilityHelp(area),
			() => dom.isHTMLElement(focused) && focused.isConnected ? focused.focus() : editor?.focus(),
			AccessibilityVerbositySettingId.CloudProjects,
		);
	}
}
