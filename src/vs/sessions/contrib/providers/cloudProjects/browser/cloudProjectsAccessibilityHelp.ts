/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { AccessibleContentProvider, AccessibleViewProviderId, AccessibleViewType } from '../../../../../platform/accessibility/browser/accessibleView.js';
import { IAccessibleViewImplementation } from '../../../../../platform/accessibility/browser/accessibleViewRegistry.js';
import { ContextKeyExpr } from '../../../../../platform/contextkey/common/contextkey.js';
import { ServicesAccessor } from '../../../../../platform/instantiation/common/instantiation.js';
import { ActiveEditorContext, FocusedViewContext } from '../../../../../workbench/common/contextkeys.js';
import { AccessibilityVerbositySettingId } from '../../../../../workbench/contrib/accessibility/browser/accessibilityConfiguration.js';
import { CloudProjectsHelpArea, getCloudProjectsAccessibilityHelp } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAccessibility.js';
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
	readonly priority = 110;
	readonly name = 'cloud-projects-help';
	readonly when = ContextKeyExpr.or(
		FocusedViewContext.isEqualTo(CLOUD_PROJECTS_VIEW_ID),
		...[...editorAreas.keys()].map(id => ActiveEditorContext.isEqualTo(id)),
	);

	getProvider(accessor: ServicesAccessor): AccessibleContentProvider | undefined {
		const editor = accessor.get(IEditorService).activeEditorPane;
		const area = editor && editorAreas.get(editor.getId()) || (dom.getActiveElement()?.closest('.cloud-projects-view') ? 'tree' : undefined);
		if (!area) {
			return undefined;
		}
		const focused = dom.getActiveElement();
		return new AccessibleContentProvider(
			AccessibleViewProviderId.CloudProjects,
			{ type: AccessibleViewType.Help },
			() => getCloudProjectsAccessibilityHelp(area),
			() => dom.isHTMLElement(focused) && focused.isConnected ? focused.focus() : editor?.focus(),
			AccessibilityVerbositySettingId.CloudProjects,
		);
	}
}
