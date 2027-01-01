/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Event } from '../../../../../base/common/event.js';
import { Disposable, MutableDisposable } from '../../../../../base/common/lifecycle.js';
import { equals } from '../../../../../base/common/arrays.js';
import { IConfigurationService } from '../../../../../platform/configuration/common/configuration.js';
import { IWorkbenchContribution } from '../../../../../workbench/common/contributions.js';
import { IViewContainersRegistry, IViewDescriptorService, Extensions as ViewContainerExtensions } from '../../../../../workbench/common/views.js';
import { Registry } from '../../../../../platform/registry/common/platform.js';
import { ISessionsListModelService } from '../../../../../workbench/contrib/sessions/browser/sessionsListModelService.js';
import { CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING, CLOUD_PROJECTS_SESSIONS_PROVIDER_ID } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { ISessionsManagementService } from '../../../../../workbench/contrib/sessions/common/sessionsManagement.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ISession } from '../../../../../workbench/services/sessions/common/session.js';
import { CLOUD_PROJECTS_SESSIONS_CONTAINER_ID, CLOUD_PROJECTS_VIEW_ID } from './cloudProjectsView.js';

/**
 * With flat navigation, leaves the coordinator chats out of the Sessions list, as the Projects section has a row for each.
 * Only the list changes: the sessions stay published, so opening, restoring and links find them as before. They are listed
 * again as soon as the Projects section can't show them.
 */
export class CloudProjectsListVisibilityContribution extends Disposable implements IWorkbenchContribution {
	static readonly ID = 'sessions.contrib.cloudProjectsListVisibility';

	private readonly _hold = this._register(new MutableDisposable());
	private _hidden: readonly ISession[] = [];

	constructor(
		@IConfigurationService private readonly _configurationService: IConfigurationService,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@ISessionsManagementService private readonly _sessionsManagementService: ISessionsManagementService,
		@ISessionsListModelService private readonly _sessionsListModelService: ISessionsListModelService,
		@IViewDescriptorService private readonly _viewDescriptorService: IViewDescriptorService,
	) {
		super();
		const container = Registry.as<IViewContainersRegistry>(ViewContainerExtensions.ViewContainersRegistry).get(CLOUD_PROJECTS_SESSIONS_CONTAINER_ID);
		const viewModel = container && this._viewDescriptorService.getViewContainerModel(container);
		if (!viewModel) {
			return;
		}
		const update = () => this._update(viewModel.visibleViewDescriptors.some(view => view.id === CLOUD_PROJECTS_VIEW_ID));
		this._register(Event.any<unknown>(
			Event.filter(this._configurationService.onDidChangeConfiguration, e => e.affectsConfiguration(CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING)),
			this._cloudProjectsService.onDidChangeEnabled,
			this._cloudProjectsService.model.onDidChange,
			this._sessionsManagementService.onDidChangeSessions,
			viewModel.onDidAddVisibleViewDescriptors,
			viewModel.onDidRemoveVisibleViewDescriptors,
		)(update));
		update();
	}

	private _update(isViewAvailable: boolean): void {
		const hidden = this._getSessionsToHide(isViewAvailable);
		if (equals(hidden, this._hidden)) {
			return;
		}
		this._hidden = hidden;
		// The new hold comes first, so a session that stays hidden is not listed in between.
		const hold = hidden.length ? this._sessionsListModelService.hideSessionsProvisionally(hidden) : undefined;
		this._hold.value = hold;
	}

	private _getSessionsToHide(isViewAvailable: boolean): readonly ISession[] {
		if (!isViewAvailable || !this._cloudProjectsService.enabled || !this._configurationService.getValue<boolean>(CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING)) {
			return [];
		}
		const { kind } = this._cloudProjectsService.model.state;
		if (kind === 'loading') {
			// The rows are back in a moment. Listing the chats meanwhile would only flicker.
			return this._hidden;
		}
		return kind === 'ready' ? this._sessionsManagementService.getSessions().filter(session => session.providerId === CLOUD_PROJECTS_SESSIONS_PROVIDER_ID) : [];
	}
}
