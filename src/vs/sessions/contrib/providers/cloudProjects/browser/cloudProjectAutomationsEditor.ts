/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectAutomations.css';
import { Codicon } from '../../../../../base/common/codicons.js';
import { localize } from '../../../../../nls.js';
import { IInstantiationService } from '../../../../../platform/instantiation/common/instantiation.js';
import { IStorageService } from '../../../../../platform/storage/common/storage.js';
import { ITelemetryService } from '../../../../../platform/telemetry/common/telemetry.js';
import { IThemeService } from '../../../../../platform/theme/common/themeService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { IEditorGroup } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { CloudProjectAutomationsView } from './cloudProjectAutomationsView.js';
import { CloudProjectPageEditor, CloudProjectPageEditorInput, registerCloudProjectPage } from './cloudProjectPageEditor.js';
import { ICloudProjectsPagesService } from './cloudProjectsPages.js';

/** The Automations of one Cloud Project. */
export class CloudProjectAutomationsEditorInput extends CloudProjectPageEditorInput {
	static readonly ID = 'sessions.input.cloudProjectAutomations';

	override get typeId(): string { return CloudProjectAutomationsEditorInput.ID; }
	override get sectionId(): string { return 'automations'; }
	protected override get pageName(): string { return localize('cloudProjects.automations.editor.name', "Automations"); }
	override getIcon() { return Codicon.calendar; }
}

/** Shows a {@link CloudProjectAutomationsEditorInput}. */
export class CloudProjectAutomationsEditor extends CloudProjectPageEditor {
	static readonly ID = 'sessions.editor.cloudProjectAutomations';

	constructor(
		group: IEditorGroup,
		@ITelemetryService telemetryService: ITelemetryService,
		@IThemeService themeService: IThemeService,
		@IStorageService storageService: IStorageService,
		@IInstantiationService instantiationService: IInstantiationService,
		@ICloudProjectsPagesService pagesService: ICloudProjectsPagesService,
	) {
		super(CloudProjectAutomationsEditor.ID, 'cloud-project-automations-editor', group, telemetryService, themeService, storageService, instantiationService, pagesService);
	}

	protected override createView(instantiationService: IInstantiationService, container: HTMLElement, project: ICloudProject): CloudProjectAutomationsView {
		return instantiationService.createInstance(CloudProjectAutomationsView, container, project);
	}
}

registerCloudProjectPage(CloudProjectAutomationsEditor, CloudProjectAutomationsEditor.ID, localize('cloudProjects.automations.editor.name', "Automations"), CloudProjectAutomationsEditorInput);
