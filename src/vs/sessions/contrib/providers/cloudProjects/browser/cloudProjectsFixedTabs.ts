/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { mainWindow } from '../../../../../base/browser/window.js';
import { RunOnceScheduler } from '../../../../../base/common/async.js';
import { onUnexpectedError } from '../../../../../base/common/errors.js';
import { Event } from '../../../../../base/common/event.js';
import { Disposable, MutableDisposable } from '../../../../../base/common/lifecycle.js';
import { autorun } from '../../../../../base/common/observable.js';
import { IConfigurationService } from '../../../../../platform/configuration/common/configuration.js';
import { observableConfigValue } from '../../../../../platform/observable/common/platformObservableUtils.js';
import { IWorkbenchContribution } from '../../../../../workbench/common/contributions.js';
import { ISessionsService } from '../../../../../workbench/contrib/sessions/browser/sessionsService.js';
import { CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { parseCloudProjectsCoordinatorResource } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsChat.js';
import { IEditorGroup, IEditorGroupsService } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { Parts } from '../../../../../workbench/services/layout/browser/layoutService.js';
import { IAgentWorkbenchLayoutService } from '../../../../browser/workbench.js';
import { ISessionEditorWorkingSetService } from '../../../layout/common/sessionEditorWorkingSet.js';
import { CloudProjectAutomationsEditorInput } from './cloudProjectAutomationsEditor.js';
import { CloudProjectInboxEditorInput } from './cloudProjectInboxEditor.js';
import { CloudProjectLibraryEditorInput } from './cloudProjectLibraryEditor.js';
import { CloudProjectOverviewEditorInput } from './cloudProjectOverviewEditor.js';
import { CloudProjectPageEditorInput } from './cloudProjectPageEditor.js';
import { CloudProjectWorkersEditorInput } from './cloudProjectWorkersEditor.js';
import { ICloudProjectsInboxCountsService } from './cloudProjectsInboxCounts.js';

/** The pages every project chat has, in tab order. */
const FIXED_PAGES = [CloudProjectOverviewEditorInput, CloudProjectInboxEditorInput, CloudProjectWorkersEditorInput, CloudProjectLibraryEditorInput, CloudProjectAutomationsEditorInput] as const;

/**
 * With flat navigation, keeps the pages of the project whose coordinator chat is shown as the first tabs of the side pane,
 * which can't be closed. The tabs are saved and restored with the chat like any other tab; this only adds what is missing,
 * puts it in order, and says which tabs are fixed.
 */
export class CloudProjectsFixedTabsContribution extends Disposable implements IWorkbenchContribution {
	static readonly ID = 'sessions.contrib.cloudProjectsFixedTabs';

	/** Every fixed tab must stay within reach in a narrow side pane, so they wrap onto another row instead of scrolling out of view. */
	private readonly _wrapTabs = this._register(new MutableDisposable());
	/** The sidebar reads the count too, but it can be hidden. */
	private readonly _countPolling = this._register(new MutableDisposable());

	constructor(
		@IConfigurationService configurationService: IConfigurationService,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@ISessionsService private readonly _sessionsService: ISessionsService,
		@ISessionEditorWorkingSetService private readonly _editorWorkingSetService: ISessionEditorWorkingSetService,
		@IEditorGroupsService private readonly _editorGroupsService: IEditorGroupsService,
		@IEditorService editorService: IEditorService,
		@IAgentWorkbenchLayoutService private readonly _layoutService: IAgentWorkbenchLayoutService,
		@ICloudProjectsInboxCountsService private readonly _inboxCountsService: ICloudProjectsInboxCountsService,
	) {
		super();
		const enabled = observableConfigValue(CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING, false, configurationService);
		// Deferred, as the tabs of a chat are saved and replaced only after the shown chat changed.
		const update = this._register(new RunOnceScheduler(() => this._update(enabled.get()), 0));
		this._register(autorun(reader => {
			this._sessionsService.gridHost.session.read(reader);
			// The tabs of the chat that was left are replaced without force, which would keep tabs that can't be closed.
			this._release(enabled.read(reader) ? this._getShownProject() : undefined);
			update.schedule();
		}));
		this._register(autorun(reader => {
			if (!this._editorWorkingSetService.restoreState.read(reader).restoring) {
				update.schedule();
			}
		}));
		this._register(autorun(reader => {
			this._updateInboxCounts(enabled.read(reader), this._inboxCountsService.counts.read(reader));
		}));
		this._register(Event.any<unknown>(
			this._cloudProjectsService.model.onDidChange,
			this._cloudProjectsService.onDidChangeEnabled,
			editorService.onDidEditorsChange,
			Event.filter(this._layoutService.onDidChangePartVisibility, event => event.partId === Parts.EDITOR_PART),
		)(() => update.schedule()));
	}

	/** The project whose own coordinator chat is shown. */
	private _getShownProject(): ICloudProject | undefined {
		const resource = this._sessionsService.gridHost.session.get()?.resource;
		const sessionId = resource && parseCloudProjectsCoordinatorResource(resource);
		if (!sessionId || !this._cloudProjectsService.enabled) {
			return undefined;
		}
		const state = this._cloudProjectsService.model.state;
		// Until the projects are listed, the tabs that were restored know their project.
		const projects = state.kind === 'ready' ? state.projects : this._getPages().map(({ page }) => page.project);
		return projects.find(project => project.coordinator?.sessionId === sessionId);
	}

	private _getPages(): { readonly group: IEditorGroup; readonly page: CloudProjectPageEditorInput }[] {
		return this._editorGroupsService.mainPart.groups.flatMap(group => group.editors.filter(editor => editor instanceof CloudProjectPageEditorInput).map(page => ({ group, page })));
	}

	private _release(shown: ICloudProject | undefined): void {
		for (const { page } of this._getPages()) {
			if (page.projectId !== shown?.projectId) {
				page.setFixed(false);
			}
		}
	}

	private _updateInboxCounts(enabled: boolean, counts: ReadonlyMap<string, number>): void {
		for (const { page } of this._getPages()) {
			if (page instanceof CloudProjectInboxEditorInput) {
				page.setWaitingCount(enabled ? counts.get(page.projectId) ?? 0 : 0);
			}
		}
	}

	private _update(enabled: boolean): void {
		if (this._editorWorkingSetService.restoreState.get().restoring) {
			return;
		}
		const project = enabled ? this._getShownProject() : undefined;
		this._release(project);
		// A closed side pane stays closed. Its tabs are completed when it opens, so nothing loads before that.
		if (!project || !this._layoutService.isVisible(Parts.EDITOR_PART, mainWindow)) {
			this._wrapTabs.clear();
			this._countPolling.clear();
			this._updateInboxCounts(enabled, this._inboxCountsService.counts.get());
			return;
		}
		this._wrapTabs.value ??= this._editorGroupsService.mainPart.enforcePartOptions({ wrapTabs: true });
		this._countPolling.value ??= this._inboxCountsService.keepFresh(this._layoutService.mainContainer);
		const group = this._editorGroupsService.mainPart.groups[0];
		const suppression = this._layoutService.suppressEditorPartAutoVisibility();
		try {
			FIXED_PAGES.forEach((page, index) => {
				const open = group.editors.find((editor): editor is CloudProjectPageEditorInput => editor instanceof page && editor.projectId === project.projectId);
				if (!open) {
					const input = new page(project);
					input.setFixed(true);
					group.openEditor(input, { pinned: true, index, inactive: true, preserveFocus: true }).catch(onUnexpectedError);
					return;
				}
				open.setFixed(true);
				if (group.getIndexOfEditor(open) !== index) {
					group.moveEditor(open, group, { index });
				}
			});
			// A fixed tab that was dragged into another group is back in its place, so the dragged one goes.
			for (const { group: other, page } of this._getPages()) {
				if (other !== group && page.projectId === project.projectId && FIXED_PAGES.some(fixed => page instanceof fixed)) {
					other.closeEditors([page], { preserveFocus: true, force: true }).catch(onUnexpectedError);
				}
			}
		} finally {
			suppression.dispose();
		}
		this._updateInboxCounts(enabled, this._inboxCountsService.counts.get());
	}
}
