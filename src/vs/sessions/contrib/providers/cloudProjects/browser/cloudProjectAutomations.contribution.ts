/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Codicon } from '../../../../../base/common/codicons.js';
import { Disposable, MutableDisposable } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { IConfigurationService } from '../../../../../platform/configuration/common/configuration.js';
import { IWorkbenchContribution, registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../workbench/common/contributions.js';
import { CLOUD_PROJECTS_ENABLED_SETTING } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { CloudProjectAutomationsEditorInput } from './cloudProjectAutomationsEditor.js';

/** Adds the Automations entry to every project while Cloud Projects is turned on. */
class CloudProjectAutomationsContribution extends Disposable implements IWorkbenchContribution {
	static readonly ID = 'sessions.cloudProjects.automations';

	private readonly _section = this._register(new MutableDisposable());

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
		this._section.value = this._cloudProjectsService.registerSection({
			id: 'automations',
			label: localize('cloudProjects.automations.section', "Automations"),
			icon: Codicon.calendar,
			order: 40,
			open: project => void this._editorService.openEditor(new CloudProjectAutomationsEditorInput(project), { pinned: true }),
		});
	}
}

registerWorkbenchContribution2(CloudProjectAutomationsContribution.ID, CloudProjectAutomationsContribution, WorkbenchPhase.AfterRestored);
