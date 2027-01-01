/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Codicon } from '../../../../../base/common/codicons.js';
import { localize2 } from '../../../../../nls.js';
import { Action2, MenuId, registerAction2 } from '../../../../../platform/actions/common/actions.js';
import { ContextKeyExpr } from '../../../../../platform/contextkey/common/contextkey.js';
import { ServicesAccessor } from '../../../../../platform/instantiation/common/instantiation.js';
import { SyncDescriptor } from '../../../../../platform/instantiation/common/descriptors.js';
import { Registry } from '../../../../../platform/registry/common/platform.js';
import { IViewContainersRegistry, IViewsRegistry, Extensions as ViewContainerExtensions, WindowEnablement } from '../../../../../workbench/common/views.js';
import { CLOUD_PROJECTS_ENABLED_SETTING } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../workbench/common/contributions.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsProvider.contribution.js';
import './cloudProjectInboxWorkers.contribution.js';
import './cloudProjectNeedsAttention.contribution.js';
import './cloudProjectSettings.contribution.js';
import { ICloudProjectsActionsService } from './cloudProjectsActionsService.js';
import './cloudProjectAutomations.contribution.js';
import './cloudProjectOverviewLibrary.contribution.js';
import { CloudProjectsFixedTabsContribution } from './cloudProjectsFixedTabs.js';
import { CloudProjectsInitialLoadContribution } from './cloudProjectsInitialLoad.js';
import { CloudProjectsListVisibilityContribution } from './cloudProjectsListVisibility.js';
import { CloudProjectsLinkHandler } from './cloudProjectsLinkHandler.js';
import { CloudProjectsPagesContribution } from './cloudProjectsPagesService.js';
import { CLOUD_PROJECTS_SESSIONS_CONTAINER_ID, CLOUD_PROJECTS_VIEW_ID, CloudProjectsViewPane } from './cloudProjectsView.js';
import { CloudProjectsAccessibilityHelp } from './cloudProjectsAccessibilityHelp.js';
import { CloudProjectsAccessibleView } from './cloudProjectsAccessibleView.js';
import { CloudProjectsNeedsAttentionAccessibilityHelp } from './cloudProjectNeedsAttentionAccessibilityHelp.js';
import { AccessibleViewRegistry } from '../../../../../platform/accessibility/browser/accessibleViewRegistry.js';

// The projects share the sidebar container of the Sessions list. While Cloud Projects is off, the view has no
// entry in it, and the sessions list shows exactly as before.
const sessionsContainer = Registry.as<IViewContainersRegistry>(ViewContainerExtensions.ViewContainersRegistry).get(CLOUD_PROJECTS_SESSIONS_CONTAINER_ID);

if (sessionsContainer) {
	Registry.as<IViewsRegistry>(ViewContainerExtensions.ViewsRegistry).registerViews([{
		id: CLOUD_PROJECTS_VIEW_ID,
		name: localize2('cloudProjects.view', "Projects"),
		containerIcon: Codicon.project,
		ctorDescriptor: new SyncDescriptor(CloudProjectsViewPane),
		canToggleVisibility: true,
		canMoveView: false,
		order: 10,
		when: ContextKeyExpr.equals(`config.${CLOUD_PROJECTS_ENABLED_SETTING}`, true),
		windowEnablement: WindowEnablement.Sessions,
	}], sessionsContainer);
}

const viewWhen = ContextKeyExpr.equals('view', CLOUD_PROJECTS_VIEW_ID);

registerAction2(class CreateCloudProjectAction extends Action2 {
	constructor() {
		super({
			id: 'sessions.cloudProjects.create',
			title: localize2('cloudProjects.createProject', "Create Project…"),
			category: localize2('cloudProjects.category', "Cloud Projects"),
			icon: Codicon.add,
			f1: true,
			precondition: ContextKeyExpr.equals(`config.${CLOUD_PROJECTS_ENABLED_SETTING}`, true),
			menu: { id: MenuId.ViewTitle, when: viewWhen, group: 'navigation', order: 1 },
		});
	}

	run(accessor: ServicesAccessor): Promise<void> {
		return accessor.get(ICloudProjectsActionsService).createProject();
	}
});

registerAction2(class RefreshCloudProjectsAction extends Action2 {
	constructor() {
		super({
			id: 'sessions.cloudProjects.refresh',
			title: localize2('cloudProjects.refresh', "Refresh Projects"),
			category: localize2('cloudProjects.category', "Cloud Projects"),
			icon: Codicon.refresh,
			f1: true,
			precondition: ContextKeyExpr.equals(`config.${CLOUD_PROJECTS_ENABLED_SETTING}`, true),
			menu: { id: MenuId.ViewTitle, when: viewWhen, group: 'navigation', order: 2 },
		});
	}

	run(accessor: ServicesAccessor): Promise<void> {
		return accessor.get(ICloudProjectsService).model.refresh({ showLoading: true });
	}
});

AccessibleViewRegistry.register(new CloudProjectsAccessibilityHelp());
AccessibleViewRegistry.register(new CloudProjectsAccessibleView());
AccessibleViewRegistry.register(new CloudProjectsNeedsAttentionAccessibilityHelp());
registerWorkbenchContribution2(CloudProjectsPagesContribution.ID, CloudProjectsPagesContribution, WorkbenchPhase.AfterRestored);
registerWorkbenchContribution2(CloudProjectsFixedTabsContribution.ID, CloudProjectsFixedTabsContribution, WorkbenchPhase.AfterRestored);
registerWorkbenchContribution2(CloudProjectsLinkHandler.ID, CloudProjectsLinkHandler, WorkbenchPhase.AfterRestored);
registerWorkbenchContribution2(CloudProjectsInitialLoadContribution.ID, CloudProjectsInitialLoadContribution, WorkbenchPhase.AfterRestored);
registerWorkbenchContribution2(CloudProjectsListVisibilityContribution.ID, CloudProjectsListVisibilityContribution, WorkbenchPhase.AfterRestored);
