/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Codicon } from '../../../../../base/common/codicons.js';
import { Disposable, DisposableStore, MutableDisposable } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { IConfigurationService } from '../../../../../platform/configuration/common/configuration.js';
import { IWorkbenchContribution, registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../workbench/common/contributions.js';
import { CLOUD_PROJECTS_ENABLED_SETTING } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { CloudProjectLibraryEditorInput } from './cloudProjectLibraryEditor.js';
import { CloudProjectOverviewEditorInput } from './cloudProjectOverviewEditor.js';

/** Adds the Overview and Library entries to every project while Cloud Projects is turned on. */
class CloudProjectOverviewLibraryContribution extends Disposable implements IWorkbenchContribution {
	static readonly ID = 'sessions.cloudProjects.overviewLibrary';

	private readonly _section = this._register(new MutableDisposable<DisposableStore>());

	constructor(
		@IConfigurationService private readonly _configurationService: IConfigurationService,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IEditorService private readonly _editorService: IEditorService,
	) {
		super();
		this._update();
		this._register(this._configurationService.onDidChangeConfiguration(event => {
			if (event.affectsConfiguration(CLOUD_PROJECTS_ENABLED_SETTING)) {
				this._update();
			}
		}));
	}

	private _update(): void {
		if (!this._configurationService.getValue<boolean>(CLOUD_PROJECTS_ENABLED_SETTING)) {
			this._section.clear();
			return;
		}
		if (this._section.value) {
			return;
		}
		this._section.value = new DisposableStore();
		const store = this._section.value;
		store.add(this._cloudProjectsService.registerSection({
			id: 'cloudProjects.overview',
			label: localize('cloudProjects.overview.section', "Overview"),
			icon: Codicon.info,
			order: 0,
			open: project => void this._editorService.openEditor(new CloudProjectOverviewEditorInput(project), { pinned: true }),
		}));
		store.add(this._cloudProjectsService.registerSection({
			id: 'cloudProjects.library',
			label: localize('cloudProjects.library.section', "Library"),
			icon: Codicon.library,
			order: 30,
			open: project => void this._editorService.openEditor(new CloudProjectLibraryEditorInput(project), { pinned: true }),
		}));
	}
}

registerWorkbenchContribution2(CloudProjectOverviewLibraryContribution.ID, CloudProjectOverviewLibraryContribution, WorkbenchPhase.AfterRestored);
