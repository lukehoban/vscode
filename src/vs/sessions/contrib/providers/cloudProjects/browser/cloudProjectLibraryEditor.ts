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
import { CloudProjectLibraryView } from './cloudProjectLibraryView.js';
import { CloudProjectPageEditor, CloudProjectPageEditorInput, registerCloudProjectPage } from './cloudProjectPageEditor.js';
import { ICloudProjectsPagesService } from './cloudProjectsPages.js';

/** The Library of one Cloud Project. */
export class CloudProjectLibraryEditorInput extends CloudProjectPageEditorInput {
	static readonly ID = 'sessions.input.cloudProjectLibrary';

	override get typeId(): string { return CloudProjectLibraryEditorInput.ID; }
	override get sectionId(): string { return 'cloudProjects.library'; }
	protected override get pageName(): string { return localize('cloudProjects.library.editor.name', "Library"); }
	override getIcon() { return Codicon.library; }
}

/** Shows a {@link CloudProjectLibraryEditorInput}. */
export class CloudProjectLibraryEditor extends CloudProjectPageEditor {
	static readonly ID = 'sessions.editor.cloudProjectLibrary';

	constructor(
		group: IEditorGroup,
		@ITelemetryService telemetryService: ITelemetryService,
		@IThemeService themeService: IThemeService,
		@IStorageService storageService: IStorageService,
		@IInstantiationService instantiationService: IInstantiationService,
		@ICloudProjectsPagesService pagesService: ICloudProjectsPagesService,
	) {
		super(CloudProjectLibraryEditor.ID, 'cloud-project-view-editor', group, telemetryService, themeService, storageService, instantiationService, pagesService);
	}

	protected override createView(instantiationService: IInstantiationService, container: HTMLElement, project: ICloudProject): CloudProjectLibraryView {
		return instantiationService.createInstance(CloudProjectLibraryView, container, project);
	}
}

registerCloudProjectPage(CloudProjectLibraryEditor, CloudProjectLibraryEditor.ID, localize('cloudProjects.library.editor.name', "Library"), CloudProjectLibraryEditorInput);
