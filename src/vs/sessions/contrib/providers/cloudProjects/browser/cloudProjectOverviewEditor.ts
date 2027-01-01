/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectViews.css';
import { CancellationToken } from '../../../../../base/common/cancellation.js';
import { Codicon } from '../../../../../base/common/codicons.js';
import { localize } from '../../../../../nls.js';
import { IEditorOptions } from '../../../../../platform/editor/common/editor.js';
import { IInstantiationService } from '../../../../../platform/instantiation/common/instantiation.js';
import { IStorageService } from '../../../../../platform/storage/common/storage.js';
import { ITelemetryService } from '../../../../../platform/telemetry/common/telemetry.js';
import { IThemeService } from '../../../../../platform/theme/common/themeService.js';
import { IEditorOpenContext } from '../../../../../workbench/common/editor.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { IEditorGroup } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { IWorkbenchLayoutService } from '../../../../../workbench/services/layout/browser/layoutService.js';
import { ISessionEditorWorkingSetService } from '../../../layout/common/sessionEditorWorkingSet.js';
import { CloudProjectOverviewView } from './cloudProjectOverviewView.js';
import { CloudProjectPageEditor, CloudProjectPageEditorInput, registerCloudProjectPage } from './cloudProjectPageEditor.js';
import { ICloudProjectsPagesService } from './cloudProjectsPages.js';

/** The Overview of one Cloud Project. */
export class CloudProjectOverviewEditorInput extends CloudProjectPageEditorInput {
	static readonly ID = 'sessions.input.cloudProjectOverview';

	override get typeId(): string { return CloudProjectOverviewEditorInput.ID; }
	override get sectionId(): string { return 'cloudProjects.overview'; }
	protected override get pageName(): string { return localize('cloudProjects.overview.editor.name', "Overview"); }
	override getIcon() { return Codicon.info; }
}

/** Shows a {@link CloudProjectOverviewEditorInput}. */
export class CloudProjectOverviewEditor extends CloudProjectPageEditor {
	static readonly ID = 'sessions.editor.cloudProjectOverview';

	private _view: CloudProjectOverviewView | undefined;
	private _looking = false;

	constructor(
		group: IEditorGroup,
		@ITelemetryService telemetryService: ITelemetryService,
		@IThemeService themeService: IThemeService,
		@IStorageService storageService: IStorageService,
		@IInstantiationService instantiationService: IInstantiationService,
		@ICloudProjectsPagesService pagesService: ICloudProjectsPagesService,
		@IWorkbenchLayoutService private readonly _layoutService: IWorkbenchLayoutService,
		@ISessionEditorWorkingSetService private readonly _editorWorkingSetService: ISessionEditorWorkingSetService,
	) {
		super(CloudProjectOverviewEditor.ID, 'cloud-project-view-editor', group, telemetryService, themeService, storageService, instantiationService, pagesService);
	}

	protected override createView(instantiationService: IInstantiationService, container: HTMLElement, project: ICloudProject): CloudProjectOverviewView {
		this._view = instantiationService.createInstance(CloudProjectOverviewView, container, project);
		if (this._looking) {
			this._view.look();
		}
		return this._view;
	}

	override setInput(input: CloudProjectOverviewEditorInput, options: IEditorOptions | undefined, context: IEditorOpenContext, token: CancellationToken): Promise<void> {
		this._looking = !this._isRestoring();
		return super.setInput(input, options, context, token);
	}

	/** Called instead of {@link setInput} when the page is opened again while it is already in front. */
	override setOptions(options: IEditorOptions | undefined): void {
		super.setOptions(options);
		if (this.input && !this._isRestoring()) {
			this._looking = true;
			this._view?.look();
		}
	}

	override clearInput(): void {
		this._looking = false;
		this._view = undefined;
		super.clearInput();
	}

	/** Tabs come back after a reload and when another chat is shown, without the user having opened them. */
	private _isRestoring(): boolean {
		return !this._layoutService.isRestored() || this._editorWorkingSetService.restoreState.get().restoring;
	}
}

registerCloudProjectPage(CloudProjectOverviewEditor, CloudProjectOverviewEditor.ID, localize('cloudProjects.overview.editor.name', "Overview"), CloudProjectOverviewEditorInput);
