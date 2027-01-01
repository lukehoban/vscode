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
import { describeCloudProjectInboxCount, joinCloudProjectAriaLabel } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAccessibility.js';
import { IEditorGroup } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { CloudProjectInboxView } from './cloudProjectInboxView.js';
import { CloudProjectPageEditor, CloudProjectPageEditorInput, registerCloudProjectPage } from './cloudProjectPageEditor.js';
import { ICloudProjectsPagesService } from './cloudProjectsPages.js';

/** The Inbox of one Cloud Project. */
export class CloudProjectInboxEditorInput extends CloudProjectPageEditorInput {
	static readonly ID = 'sessions.input.cloudProjectInbox';

	override get typeId(): string { return CloudProjectInboxEditorInput.ID; }
	override get sectionId(): string { return 'inbox'; }
	protected override get pageName(): string { return localize('cloudProjects.inbox.editor.name', "Inbox"); }
	override getIcon() { return Codicon.inbox; }

	private _waiting = 0;

	/** Shows how many items wait for the user in the tab; zero shows no number. */
	setWaitingCount(count: number): void {
		if (count !== this._waiting) {
			this._waiting = count;
			this._onDidChangeLabel.fire();
		}
	}

	override getName(): string {
		const name = super.getName();
		return this._waiting ? localize('cloudProjects.inbox.editor.nameWithCount', "{0} ({1})", name, this._waiting) : name;
	}

	override getAriaLabel(): string {
		return joinCloudProjectAriaLabel(super.getAriaLabel(), describeCloudProjectInboxCount(this._waiting));
	}
}

/** Shows a {@link CloudProjectInboxEditorInput}. */
export class CloudProjectInboxEditor extends CloudProjectPageEditor {
	static readonly ID = 'sessions.editor.cloudProjectInbox';

	constructor(
		group: IEditorGroup,
		@ITelemetryService telemetryService: ITelemetryService,
		@IThemeService themeService: IThemeService,
		@IStorageService storageService: IStorageService,
		@IInstantiationService instantiationService: IInstantiationService,
		@ICloudProjectsPagesService pagesService: ICloudProjectsPagesService,
	) {
		super(CloudProjectInboxEditor.ID, 'cloud-project-inbox-editor', group, telemetryService, themeService, storageService, instantiationService, pagesService);
	}

	protected override createView(instantiationService: IInstantiationService, container: HTMLElement, project: ICloudProject): CloudProjectInboxView {
		return instantiationService.createInstance(CloudProjectInboxView, container, project);
	}
}

registerCloudProjectPage(CloudProjectInboxEditor, CloudProjectInboxEditor.ID, localize('cloudProjects.inbox.editor.name', "Inbox"), CloudProjectInboxEditorInput);
