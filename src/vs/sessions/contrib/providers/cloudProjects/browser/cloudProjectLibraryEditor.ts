/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectViews.css';
import * as dom from '../../../../../base/browser/dom.js';
import { CancellationToken } from '../../../../../base/common/cancellation.js';
import { Codicon } from '../../../../../base/common/codicons.js';
import { MutableDisposable } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { IEditorOptions, IModalEditorOptions, IModalEditorOptionsProvider } from '../../../../../platform/editor/common/editor.js';
import { SyncDescriptor } from '../../../../../platform/instantiation/common/descriptors.js';
import { IInstantiationService } from '../../../../../platform/instantiation/common/instantiation.js';
import { Registry } from '../../../../../platform/registry/common/platform.js';
import { IStorageService } from '../../../../../platform/storage/common/storage.js';
import { ITelemetryService } from '../../../../../platform/telemetry/common/telemetry.js';
import { IThemeService } from '../../../../../platform/theme/common/themeService.js';
import { EditorPaneDescriptor, IEditorPaneRegistry } from '../../../../../workbench/browser/editor.js';
import { EditorPane } from '../../../../../workbench/browser/parts/editor/editorPane.js';
import { EditorExtensions, EditorInputCapabilities, IEditorOpenContext, IUntypedEditorInput } from '../../../../../workbench/common/editor.js';
import { EditorInput } from '../../../../../workbench/common/editor/editorInput.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { IEditorGroup } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { CloudProjectLibraryView } from './cloudProjectLibraryView.js';

/** The Library of one Cloud Project, shown in a modal editor. */
export class CloudProjectLibraryEditorInput extends EditorInput implements IModalEditorOptionsProvider {
	static readonly ID = 'sessions.input.cloudProjectLibrary';
	readonly resource = undefined;

	constructor(readonly project: ICloudProject) {
		super();
	}

	override get typeId(): string { return CloudProjectLibraryEditorInput.ID; }
	override get capabilities(): EditorInputCapabilities {
		return super.capabilities | EditorInputCapabilities.RequiresModal;
	}
	override getName(): string { return localize('cloudProjects.library.editor.name', "Library"); }
	override getDescription(): string { return this.project.name; }
	override getIcon() { return Codicon.library; }
	override matches(other: EditorInput | IUntypedEditorInput): boolean {
		return super.matches(other) || (other instanceof CloudProjectLibraryEditorInput && other.project.projectId === this.project.projectId);
	}
	getModalEditorOptions(): IModalEditorOptions {
		return { compactHeader: true, canMoveToEditorArea: false };
	}
}

export class CloudProjectLibraryEditor extends EditorPane {
	static readonly ID = 'sessions.editor.cloudProjectLibrary';
	private _container: HTMLElement | undefined;
	private readonly _view = this._register(new MutableDisposable<CloudProjectLibraryView>());

	constructor(
		group: IEditorGroup,
		@ITelemetryService telemetryService: ITelemetryService,
		@IThemeService themeService: IThemeService,
		@IStorageService storageService: IStorageService,
		@IInstantiationService private readonly _instantiationService: IInstantiationService,
	) {
		super(CloudProjectLibraryEditor.ID, group, telemetryService, themeService, storageService);
	}

	protected override createEditor(parent: HTMLElement): void {
		this._container = dom.append(parent, dom.$('.cloud-project-view-editor'));
	}

	override async setInput(input: CloudProjectLibraryEditorInput, options: IEditorOptions | undefined, context: IEditorOpenContext, token: CancellationToken): Promise<void> {
		await super.setInput(input, options, context, token);
		if (token.isCancellationRequested || !this._container) {
			return;
		}
		dom.clearNode(this._container);
		this._view.value = this._instantiationService.createInstance(CloudProjectLibraryView, this._container, input.project);
	}

	override clearInput(): void {
		this._view.clear();
		super.clearInput();
	}

	override focus(): void {
		super.focus();
		this._view.value?.focus();
	}

	layout(): void { }
}

Registry.as<IEditorPaneRegistry>(EditorExtensions.EditorPane).registerEditorPane(
	EditorPaneDescriptor.create(CloudProjectLibraryEditor, CloudProjectLibraryEditor.ID, localize('cloudProjects.library.editor.name', "Library")),
	[new SyncDescriptor(CloudProjectLibraryEditorInput)]
);
