/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectInboxWorkers.css';
import { Codicon } from '../../../../../base/common/codicons.js';
import { localize } from '../../../../../nls.js';
import { IInstantiationService } from '../../../../../platform/instantiation/common/instantiation.js';
import { IStorageService } from '../../../../../platform/storage/common/storage.js';
import { ITelemetryService } from '../../../../../platform/telemetry/common/telemetry.js';
import { IThemeService } from '../../../../../platform/theme/common/themeService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { IEditorGroup } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { CloudProjectWorkersView } from './cloudProjectWorkersView.js';
import { CloudProjectPageEditor, CloudProjectPageEditorInput, registerCloudProjectPage } from './cloudProjectPageEditor.js';
import { ICloudProjectsPagesService } from './cloudProjectsPages.js';

/** The Workers of one Cloud Project. */
export class CloudProjectWorkersEditorInput extends CloudProjectPageEditorInput {
	static readonly ID = 'sessions.input.cloudProjectWorkers';

	override get typeId(): string { return CloudProjectWorkersEditorInput.ID; }
	override get sectionId(): string { return 'cloudProjects.workers'; }
	protected override get pageName(): string { return localize('cloudProjects.workers.editor.name', "Workers"); }
	override getIcon() { return Codicon.organization; }
}

/** Shows a {@link CloudProjectWorkersEditorInput}. */
export class CloudProjectWorkersEditor extends CloudProjectPageEditor {
	static readonly ID = 'sessions.editor.cloudProjectWorkers';

	constructor(
		group: IEditorGroup,
		@ITelemetryService telemetryService: ITelemetryService,
		@IThemeService themeService: IThemeService,
		@IStorageService storageService: IStorageService,
		@IInstantiationService instantiationService: IInstantiationService,
		@ICloudProjectsPagesService pagesService: ICloudProjectsPagesService,
	) {
		super(CloudProjectWorkersEditor.ID, 'cloud-project-workers-editor', group, telemetryService, themeService, storageService, instantiationService, pagesService);
	}

	protected override createView(instantiationService: IInstantiationService, container: HTMLElement, project: ICloudProject): CloudProjectWorkersView {
		return instantiationService.createInstance(CloudProjectWorkersView, container, project);
	}
}

registerCloudProjectPage(CloudProjectWorkersEditor, CloudProjectWorkersEditor.ID, localize('cloudProjects.workers.editor.name', "Workers"), CloudProjectWorkersEditorInput);
