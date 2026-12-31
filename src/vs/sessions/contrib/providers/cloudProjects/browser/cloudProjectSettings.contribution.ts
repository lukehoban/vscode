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
import { EditorExtensions } from '../../../../../workbench/common/editor.js';
import { registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../workbench/common/contributions.js';
import { CLOUD_PROJECTS_ENABLED_SETTING } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { CloudProjectSettingsEditor } from './cloudProjectSettingsEditor.js';
import { CloudProjectSettingsEditorInput } from './cloudProjectSettingsEditorInput.js';
import { ICloudProjectsPagesService } from './cloudProjectsPagesService.js';
import { CLOUD_PROJECTS_VIEW_ID } from './cloudProjectsView.js';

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
			id: 'settings',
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
