/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Codicon } from '../../../../../base/common/codicons.js';
import { Disposable } from '../../../../../base/common/lifecycle.js';
import { localize, localize2 } from '../../../../../nls.js';
import { Action2, MenuId, registerAction2 } from '../../../../../platform/actions/common/actions.js';
import { ContextKeyExpr } from '../../../../../platform/contextkey/common/contextkey.js';
import { SyncDescriptor } from '../../../../../platform/instantiation/common/descriptors.js';
import { ServicesAccessor } from '../../../../../platform/instantiation/common/instantiation.js';
import { Registry } from '../../../../../platform/registry/common/platform.js';
import { EditorPaneDescriptor, IEditorPaneRegistry } from '../../../../../workbench/browser/editor.js';
import { ActiveEditorContext } from '../../../../../workbench/common/contextkeys.js';
import { EditorExtensions } from '../../../../../workbench/common/editor.js';
import { registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../workbench/common/contributions.js';
import { Menus } from '../../../../../workbench/contrib/sessions/browser/menus.js';
import { CLOUD_PROJECTS_ENABLED_SETTING, CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { CloudProjectAutomationsEditor } from './cloudProjectAutomationsEditor.js';
import { CloudProjectInboxEditor } from './cloudProjectInboxEditor.js';
import { CloudProjectLibraryEditor } from './cloudProjectLibraryEditor.js';
import { CloudProjectOverviewEditor } from './cloudProjectOverviewEditor.js';
import { CloudProjectPageEditorInput } from './cloudProjectPageEditor.js';
import { CloudProjectWorkersEditor } from './cloudProjectWorkersEditor.js';
import { CloudProjectSettingsEditor } from './cloudProjectSettingsEditor.js';
import { CloudProjectSettingsEditorInput } from './cloudProjectSettingsEditorInput.js';
import { ICloudProjectsPagesService } from './cloudProjectsPages.js';
import { CLOUD_PROJECTS_SETTINGS_SECTION_ID, CLOUD_PROJECTS_VIEW_ID } from './cloudProjectsView.js';

Registry.as<IEditorPaneRegistry>(EditorExtensions.EditorPane).registerEditorPane(
	EditorPaneDescriptor.create(CloudProjectSettingsEditor, CloudProjectSettingsEditor.ID, localize('cloudProjects.settings.editor', "Cloud Projects Settings")),
	[new SyncDescriptor(CloudProjectSettingsEditorInput)],
);

/** Adds the Settings entry under every project. Opening it only reads settings. */
class CloudProjectSettingsContribution extends Disposable {

	static readonly ID = 'sessions.contrib.cloudProjects.settings';

	constructor(
		@ICloudProjectsService cloudProjectsService: ICloudProjectsService,
		@ICloudProjectsPagesService pagesService: ICloudProjectsPagesService,
	) {
		super();
		this._register(cloudProjectsService.registerSection({
			id: CLOUD_PROJECTS_SETTINGS_SECTION_ID,
			label: localize('cloudProjects.settings.section', "Settings"),
			icon: Codicon.settingsGear,
			order: 100,
			open: project => {
				const state = cloudProjectsService.model.state;
				const shared = state.kind === 'ready' && state.shared.some(candidate => candidate.projectId === project.projectId);
				void pagesService.openPage(project, new CloudProjectSettingsEditorInput({ kind: 'project', project, shared }));
			},
		}));
	}
}

registerWorkbenchContribution2(CloudProjectSettingsContribution.ID, CloudProjectSettingsContribution, WorkbenchPhase.AfterRestored);

/** The gear of the project pages. With the project tree, Settings has its own row instead. */
registerAction2(class OpenCloudProjectSettingsAction extends Action2 {
	constructor() {
		super({
			id: 'sessions.cloudProjects.openProjectSettings',
			title: localize2('cloudProjects.settings.open', "Open Project Settings"),
			category: localize2('cloudProjects.category', "Cloud Projects"),
			icon: Codicon.settingsGear,
			f1: false,
			menu: {
				id: Menus.SessionsEditorTitle,
				when: ContextKeyExpr.and(
					ContextKeyExpr.equals(`config.${CLOUD_PROJECTS_ENABLED_SETTING}`, true),
					ContextKeyExpr.equals(`config.${CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING}`, true),
					ContextKeyExpr.or(...[CloudProjectOverviewEditor.ID, CloudProjectWorkersEditor.ID, CloudProjectLibraryEditor.ID, CloudProjectAutomationsEditor.ID, CloudProjectInboxEditor.ID].map(id => ActiveEditorContext.isEqualTo(id))),
				),
				group: 'navigation',
				order: 1,
			},
		});
	}

	run(accessor: ServicesAccessor): void {
		const page = accessor.get(IEditorService).activeEditor;
		if (page instanceof CloudProjectPageEditorInput) {
			accessor.get(ICloudProjectsService).sections.find(section => section.id === CLOUD_PROJECTS_SETTINGS_SECTION_ID)?.open(page.project);
		}
	}
});

registerAction2(class OpenCloudProjectsAccountSettingsAction extends Action2 {
	constructor() {
		super({
			id: 'sessions.cloudProjects.openAccountSettings',
			title: localize2('cloudProjects.account.open', "Open Cloud Projects Account Settings"),
			category: localize2('cloudProjects.category', "Cloud Projects"),
			f1: true,
			precondition: ContextKeyExpr.equals(`config.${CLOUD_PROJECTS_ENABLED_SETTING}`, true),
			menu: { id: MenuId.ViewTitle, when: ContextKeyExpr.equals('view', CLOUD_PROJECTS_VIEW_ID), group: '1_settings', order: 1 },
		});
	}

	async run(accessor: ServicesAccessor): Promise<void> {
		await accessor.get(IEditorService).openEditor(new CloudProjectSettingsEditorInput({ kind: 'account' }), { pinned: true });
	}
});
