/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectPage.css';
import * as dom from '../../../../../base/browser/dom.js';
import { CancellationToken } from '../../../../../base/common/cancellation.js';
import { Emitter } from '../../../../../base/common/event.js';
import { DisposableMap, DisposableStore, IDisposable, toDisposable } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { IConfigurationService } from '../../../../../platform/configuration/common/configuration.js';
import { IEditorOptions } from '../../../../../platform/editor/common/editor.js';
import { SyncDescriptor } from '../../../../../platform/instantiation/common/descriptors.js';
import { BrandedService, IInstantiationService } from '../../../../../platform/instantiation/common/instantiation.js';
import { Registry } from '../../../../../platform/registry/common/platform.js';
import { IStorageService } from '../../../../../platform/storage/common/storage.js';
import { ITelemetryService } from '../../../../../platform/telemetry/common/telemetry.js';
import { IThemeService } from '../../../../../platform/theme/common/themeService.js';
import { EditorPaneDescriptor, IEditorPaneRegistry } from '../../../../../workbench/browser/editor.js';
import { EditorPane } from '../../../../../workbench/browser/parts/editor/editorPane.js';
import { EditorExtensions, EditorInputCapabilities, IEditorFactoryRegistry, IEditorOpenContext, IEditorSerializer, IUntypedEditorInput } from '../../../../../workbench/common/editor.js';
import { EditorInput } from '../../../../../workbench/common/editor/editorInput.js';
import { CLOUD_PROJECTS_ENABLED_SETTING } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { deserializeCloudProjectPage, ICloudProjectPage, serializeCloudProjectPage } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsPages.js';
import { IEditorGroup } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { CloudProjectChatNotice } from './cloudProjectChatNotice.js';
import { ICloudProjectsPagesService } from './cloudProjectsPages.js';

/** One page of a Cloud Project, shown as a tab beside the coordinator chat. There is one tab per page and project. */
export abstract class CloudProjectPageEditorInput extends EditorInput implements ICloudProjectPage {
	readonly resource = undefined;
	private _showProjectName = false;
	private _fixed = false;

	private readonly _onDidChangeCoordinator = this._register(new Emitter<void>());
	/** Fires when the project got a coordinator after the tab was opened. */
	readonly onDidChangeCoordinator = this._onDidChangeCoordinator.event;

	constructor(private _project: ICloudProject) {
		super();
	}

	/** The project as it was last listed. */
	get project(): ICloudProject { return this._project; }

	get projectId(): string { return this._project.projectId; }

	/** The section of the project tree that opens this page. */
	abstract readonly sectionId: string;

	/** Whether the tab is one of the fixed tabs of the project whose chat is shown, which can't be closed. */
	get isFixed(): boolean { return this._fixed; }

	setFixed(fixed: boolean): void {
		if (fixed !== this._fixed) {
			this._fixed = fixed;
			this._onDidChangeCapabilities.fire();
		}
	}

	override get capabilities(): EditorInputCapabilities {
		return this._fixed ? super.capabilities | EditorInputCapabilities.CannotClose : super.capabilities;
	}

	/** What the page shows, such as "Overview". */
	protected abstract readonly pageName: string;

	override getName(): string {
		return this._showProjectName ? this.getTitle() : this.pageName;
	}
	override getDescription(): string { return this._project.name; }
	override getTitle(): string {
		return localize('cloudProjects.page.title', "{0} - {1}", this.pageName, this._project.name);
	}
	override matches(other: EditorInput | IUntypedEditorInput): boolean {
		return super.matches(other) || (other instanceof CloudProjectPageEditorInput && other.typeId === this.typeId && other.project.projectId === this._project.projectId);
	}

	override copy(): CloudProjectPageEditorInput {
		return new (this.constructor as new (project: ICloudProject) => CloudProjectPageEditorInput)(this._project);
	}

	/** Takes over what a newer list says about the project, and whether the tab must name it. */
	update(project: ICloudProject, showProjectName: boolean): void {
		const labelChanged = project.name !== this._project.name || showProjectName !== this._showProjectName;
		const coordinatorChanged = project.coordinator?.sessionId !== this._project.coordinator?.sessionId;
		this._project = project;
		this._showProjectName = showProjectName;
		if (labelChanged) {
			this._onDidChangeLabel.fire();
		}
		if (coordinatorChanged) {
			this._onDidChangeCoordinator.fire();
		}
	}
}

/** A view that fills a page tab. */
export interface ICloudProjectPageView extends IDisposable {
	focus(): void;
	/**
	 * Implemented by views that hold unsaved input: they are kept while another tab is in front, instead of being created
	 * again. Called when the tab is shown again, to catch up without losing that input.
	 */
	reveal?(): void;
}

interface IShownView extends IDisposable {
	readonly element: HTMLElement;
	readonly view: ICloudProjectPageView;
}

/** Shows the view of a {@link CloudProjectPageEditorInput}. */
export abstract class CloudProjectPageEditor extends EditorPane {
	private _container: HTMLElement | undefined;
	private _chatNotice: CloudProjectChatNotice | undefined;
	private readonly _views = this._register(new DisposableMap<EditorInput, IShownView>());
	private _shown: IShownView | undefined;

	constructor(
		id: string,
		private readonly _containerClass: string,
		group: IEditorGroup,
		@ITelemetryService telemetryService: ITelemetryService,
		@IThemeService themeService: IThemeService,
		@IStorageService storageService: IStorageService,
		@IInstantiationService private readonly _instantiationService: IInstantiationService,
		@ICloudProjectsPagesService private readonly _pagesService: ICloudProjectsPagesService,
	) {
		super(id, group, telemetryService, themeService, storageService);
	}

	protected abstract createView(instantiationService: IInstantiationService, container: HTMLElement, project: ICloudProject): ICloudProjectPageView;

	protected override createEditor(parent: HTMLElement): void {
		this._container = dom.append(parent, dom.$(`.cloud-project-page-editor.${this._containerClass}`));
		// Clicking a blank area keeps focus in the page, which its accessibility help depends on.
		this._container.tabIndex = -1;
		this._container.setAttribute('role', 'group');
		this._chatNotice = this._register(this._instantiationService.createInstance(CloudProjectChatNotice, this._container, () => this.focus()));
	}

	override async setInput(input: CloudProjectPageEditorInput, options: IEditorOptions | undefined, context: IEditorOpenContext, token: CancellationToken): Promise<void> {
		await super.setInput(input, options, context, token);
		if (token.isCancellationRequested || !this._container) {
			return;
		}
		this._container.setAttribute('aria-label', input.getTitle());
		this._chatNotice?.setPage({ input, project: input.project });
		this._hideView();
		const kept = this._views.get(input);
		if (kept) {
			dom.show(kept.element);
			kept.view.reveal?.();
			this._shown = kept;
			return;
		}
		this._createShownView(this._container, input);
	}

	private _createShownView(container: HTMLElement, input: CloudProjectPageEditorInput): void {
		const store = new DisposableStore();
		const element = dom.append(container, dom.$('.cloud-project-page'));
		store.add(toDisposable(() => element.remove()));
		const view = store.add(this.createView(this._instantiationService, element, input.project));
		store.add(input.onWillDispose(() => this._disposeView(input)));
		if (!view.reveal) {
			store.add(input.onDidChangeCoordinator(() => {
				this._hideView();
				this._createShownView(container, input);
			}));
		}
		this._shown = { element, view, dispose: () => store.dispose() };
		this._views.set(input, this._shown);
	}

	override clearInput(): void {
		this._chatNotice?.setPage(undefined);
		this._hideView();
		super.clearInput();
	}

	private _hideView(): void {
		const shown = this._shown;
		this._shown = undefined;
		if (!shown) {
			return;
		}
		if (shown.view.reveal) {
			dom.hide(shown.element);
			return;
		}
		for (const [input, view] of this._views) {
			if (view === shown) {
				this._views.deleteAndDispose(input);
			}
		}
	}

	private _disposeView(input: EditorInput): void {
		if (this._shown === this._views.get(input)) {
			this._shown = undefined;
		}
		this._views.deleteAndDispose(input);
	}

	override focus(): void {
		super.focus();
		if (this._pagesService.isPointerInput) {
			// A click must not draw the focus ring of the first control. Focus still enters the page, and Tab goes on to that control.
			this._container?.focus();
			return;
		}
		this._shown?.view.focus();
	}

	layout(): void { }
}

/** Keeps a page tab when its chat is shown again and after a reload. Only what the page needs before the projects are listed is stored. */
class CloudProjectPageEditorSerializer implements IEditorSerializer {

	constructor(private readonly _createInput: (project: ICloudProject) => CloudProjectPageEditorInput) { }

	canSerialize(): boolean {
		return true;
	}

	serialize(editor: EditorInput): string | undefined {
		return editor instanceof CloudProjectPageEditorInput ? serializeCloudProjectPage(editor.project) : undefined;
	}

	deserialize(instantiationService: IInstantiationService, serialized: string): EditorInput | undefined {
		if (!instantiationService.invokeFunction(accessor => accessor.get(IConfigurationService).getValue<boolean>(CLOUD_PROJECTS_ENABLED_SETTING))) {
			return undefined;
		}
		const project = deserializeCloudProjectPage(serialized);
		return project && this._createInput(project);
	}
}

/** Registers the pane of a page and how its tabs are restored. */
export function registerCloudProjectPage<Services extends BrandedService[]>(
	editor: { new(group: IEditorGroup, ...services: Services): CloudProjectPageEditor },
	editorId: string,
	name: string,
	input: { readonly ID: string; new(project: ICloudProject): CloudProjectPageEditorInput },
): void {
	Registry.as<IEditorPaneRegistry>(EditorExtensions.EditorPane).registerEditorPane(EditorPaneDescriptor.create(editor, editorId, name), [new SyncDescriptor(input)]);
	Registry.as<IEditorFactoryRegistry>(EditorExtensions.EditorFactory).registerEditorSerializer(input.ID, class extends CloudProjectPageEditorSerializer {
		constructor() {
			super(project => new input(project));
		}
	});
}
