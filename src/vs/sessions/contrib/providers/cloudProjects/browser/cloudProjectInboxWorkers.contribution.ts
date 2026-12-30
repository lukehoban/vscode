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
import { CloudProjectInboxEditorInput } from './cloudProjectInboxEditor.js';
import { CloudProjectWorkersEditorInput } from './cloudProjectWorkersEditor.js';

/** Adds the Inbox and Workers entries to every project while Cloud Projects is turned on. */
class CloudProjectInboxWorkersContribution extends Disposable implements IWorkbenchContribution {
	static readonly ID = 'sessions.cloudProjects.inboxWorkers';

	private readonly _sections = this._register(new MutableDisposable<DisposableStore>());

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
			this._sections.clear();
			return;
		}
		if (this._sections.value) {
			return;
		}
		const store = new DisposableStore();
		store.add(this._cloudProjectsService.registerSection({
			id: 'inbox',
			label: localize('cloudProjects.inbox.section', "Inbox"),
			icon: Codicon.inbox,
			order: 10,
			open: project => void this._editorService.openEditor(new CloudProjectInboxEditorInput(project), { pinned: true }),
		}));
		store.add(this._cloudProjectsService.registerSection({
			id: 'cloudProjects.workers',
			label: localize('cloudProjects.workers.section', "Workers"),
			icon: Codicon.organization,
			order: 20,
			open: project => void this._editorService.openEditor(new CloudProjectWorkersEditorInput(project), { pinned: true }),
		}));
		this._sections.value = store;
	}
}

registerWorkbenchContribution2(CloudProjectInboxWorkersContribution.ID, CloudProjectInboxWorkersContribution, WorkbenchPhase.AfterRestored);
