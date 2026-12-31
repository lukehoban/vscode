/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectViews.css';
import { Codicon } from '../../../../../base/common/codicons.js';
import { localize } from '../../../../../nls.js';
import { IInstantiationService } from '../../../../../platform/instantiation/common/instantiation.js';
import { IStorageService } from '../../../../../platform/storage/common/storage.js';
import { ITelemetryService } from '../../../../../platform/telemetry/common/telemetry.js';
import { IThemeService } from '../../../../../platform/theme/common/themeService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { IEditorGroup } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { CloudProjectOverviewView } from './cloudProjectOverviewView.js';
import { CloudProjectPageEditor, CloudProjectPageEditorInput, registerCloudProjectPage } from './cloudProjectPageEditor.js';

/** The Overview of one Cloud Project. */
export class CloudProjectOverviewEditorInput extends CloudProjectPageEditorInput {
	static readonly ID = 'sessions.input.cloudProjectOverview';

	override get typeId(): string { return CloudProjectOverviewEditorInput.ID; }
	protected override get pageName(): string { return localize('cloudProjects.overview.editor.name', "Overview"); }
	override getIcon() { return Codicon.info; }
}

/** Shows a {@link CloudProjectOverviewEditorInput}. */
export class CloudProjectOverviewEditor extends CloudProjectPageEditor {
	static readonly ID = 'sessions.editor.cloudProjectOverview';

	constructor(
		group: IEditorGroup,
		@ITelemetryService telemetryService: ITelemetryService,
		@IThemeService themeService: IThemeService,
		@IStorageService storageService: IStorageService,
		@IInstantiationService instantiationService: IInstantiationService,
	) {
		super(CloudProjectOverviewEditor.ID, 'cloud-project-view-editor', group, telemetryService, themeService, storageService, instantiationService);
	}

	protected override createView(instantiationService: IInstantiationService, container: HTMLElement, project: ICloudProject): CloudProjectOverviewView {
		return instantiationService.createInstance(CloudProjectOverviewView, container, project);
	}
}

registerCloudProjectPage(CloudProjectOverviewEditor, CloudProjectOverviewEditor.ID, localize('cloudProjects.overview.editor.name', "Overview"), CloudProjectOverviewEditorInput);
