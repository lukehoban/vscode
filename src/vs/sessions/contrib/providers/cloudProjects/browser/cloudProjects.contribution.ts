/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { getCloudProjectSessionTabTitle } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsWorkersPresentation.js';
import { Codicon } from '../../../../../base/common/codicons.js';
import { localize2 } from '../../../../../nls.js';
import { Action2, MenuId, registerAction2 } from '../../../../../platform/actions/common/actions.js';
import { ContextKeyExpr } from '../../../../../platform/contextkey/common/contextkey.js';
import { ServicesAccessor } from '../../../../../platform/instantiation/common/instantiation.js';
import { SyncDescriptor } from '../../../../../platform/instantiation/common/descriptors.js';
import { Registry } from '../../../../../platform/registry/common/platform.js';
import { IViewContainersRegistry, IViewsRegistry, Extensions as ViewContainerExtensions, WindowEnablement } from '../../../../../workbench/common/views.js';
import { CLOUD_PROJECTS_ENABLED_SETTING } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { Disposable } from '../../../../../base/common/lifecycle.js';
import { IWorkbenchContribution, registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../workbench/common/contributions.js';
import { IChatWidgetService } from '../../../../../workbench/contrib/chat/browser/chat.js';
import { getCloudProjectsSharedResource } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsShared.js';
import { getCloudProjectsCoordinatorResource } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsChat.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsProvider.contribution.js';
import './cloudProjectInboxWorkers.contribution.js';
import './cloudProjectNeedsAttention.contribution.js';
import './cloudProjectSettings.contribution.js';
import { ACTIVE_GROUP } from '../../../../../workbench/services/editor/common/editorService.js';
import { ICloudProjectsActionsService } from './cloudProjectsActionsService.js';
import './cloudProjectAutomations.contribution.js';
import './cloudProjectOverviewLibrary.contribution.js';
import { CloudProjectsLinkHandler } from './cloudProjectsLinkHandler.js';
import { CLOUD_PROJECTS_VIEW_ID, CloudProjectsViewPane } from './cloudProjectsView.js';
import { CloudProjectsAccessibilityHelp } from './cloudProjectsAccessibilityHelp.js';
import { CloudProjectsAccessibleView } from './cloudProjectsAccessibleView.js';
import { CloudProjectsNeedsAttentionAccessibilityHelp } from './cloudProjectNeedsAttentionAccessibilityHelp.js';
import { AccessibleViewRegistry } from '../../../../../platform/accessibility/browser/accessibleViewRegistry.js';

// The projects share the sidebar container of the Sessions list. While Cloud Projects is off, the view has no
// entry in it, and the sessions list shows exactly as before.
const SESSIONS_CONTAINER_ID = 'agentic.workbench.view.sessionsContainer';
const sessionsContainer = Registry.as<IViewContainersRegistry>(ViewContainerExtensions.ViewContainersRegistry).get(SESSIONS_CONTAINER_ID);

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

/** Shows a project's coordinator or worker conversation when the tree asks for it. Reading a conversation never starts a sandbox. */
class CloudProjectsCoordinatorOpener extends Disposable implements IWorkbenchContribution {

	static readonly ID = 'sessions.contrib.cloudProjectsCoordinatorOpener';

	constructor(
		@ICloudProjectsService cloudProjectsService: ICloudProjectsService,
		@IChatWidgetService chatWidgetService: IChatWidgetService,
	) {
		super();
		this._register(cloudProjectsService.onDidRequestOpenSession(request => {
			// Coordinator and worker conversations share the chat resource; opening one only reads it.
			// The Agents Window has no Chat view, so the conversation opens in a chat editor.
			void chatWidgetService.openSession(request.shared ? getCloudProjectsSharedResource(request.sessionId) : getCloudProjectsCoordinatorResource(request.sessionId), ACTIVE_GROUP, { pinned: true, title: { fallback: getCloudProjectSessionTabTitle(request.title, request.project.name) } });
		}));
	}
}

AccessibleViewRegistry.register(new CloudProjectsAccessibilityHelp());
AccessibleViewRegistry.register(new CloudProjectsAccessibleView());
AccessibleViewRegistry.register(new CloudProjectsNeedsAttentionAccessibilityHelp());
registerWorkbenchContribution2(CloudProjectsCoordinatorOpener.ID, CloudProjectsCoordinatorOpener, WorkbenchPhase.AfterRestored);
registerWorkbenchContribution2(CloudProjectsLinkHandler.ID, CloudProjectsLinkHandler, WorkbenchPhase.AfterRestored);
