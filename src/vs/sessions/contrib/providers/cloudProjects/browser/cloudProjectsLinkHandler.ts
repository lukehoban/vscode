/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Disposable } from '../../../../../base/common/lifecycle.js';
import { URI } from '../../../../../base/common/uri.js';
import { localize } from '../../../../../nls.js';
import { IDialogService } from '../../../../../platform/dialogs/common/dialogs.js';
import { INotificationService } from '../../../../../platform/notification/common/notification.js';
import { IProductService } from '../../../../../platform/product/common/productService.js';
import { IURLHandler, IURLService } from '../../../../../platform/url/common/url.js';
import { IViewsService } from '../../../../../workbench/services/views/common/viewsService.js';
import { IWorkbenchContribution } from '../../../../../workbench/common/contributions.js';
import { CloudProjectsLinkTab, CloudProjectsLinkOutcome, parseCloudProjectsLink, resolveCloudProjectsLink } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsLinks.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProjectsActionsService } from './cloudProjectsActionsService.js';
import { CLOUD_PROJECTS_VIEW_ID } from './cloudProjectsView.js';

const TAB_SECTION_IDS: Readonly<Record<CloudProjectsLinkTab, string>> = {
	inbox: 'inbox',
	workers: 'cloudProjects.workers',
	overview: 'cloudProjects.overview',
	library: 'cloudProjects.library',
	automations: 'automations',
	settings: 'settings',
};

/**
 * Opens Cloud Projects views from `{product scheme}://cloud-projects/...` links. A link only opens views: it never
 * sends, creates or changes anything, and it never opens a conversation without asking first.
 */
export class CloudProjectsLinkHandler extends Disposable implements IWorkbenchContribution, IURLHandler {

	static readonly ID = 'sessions.contrib.cloudProjectsLinkHandler';

	constructor(
		@IURLService urlService: IURLService,
		@IProductService private readonly productService: IProductService,
		@ICloudProjectsService private readonly cloudProjectsService: ICloudProjectsService,
		@ICloudProjectsActionsService private readonly actionsService: ICloudProjectsActionsService,
		@IViewsService private readonly viewsService: IViewsService,
		@IDialogService private readonly dialogService: IDialogService,
		@INotificationService private readonly notificationService: INotificationService,
	) {
		super();
		this._register(urlService.registerHandler(this));
	}

	async handleURL(uri: URI): Promise<boolean> {
		const link = parseCloudProjectsLink(uri, this.productService.urlProtocol);
		if (link === undefined) {
			return false;
		}
		const service = this.cloudProjectsService;
		const outcome = await resolveCloudProjectsLink(link, {
			enabled: service.enabled,
			model: service.model,
			listWorkers: scope => service.data.listProjectWorkers(scope),
		});
		await this._open(outcome);
		return true;
	}

	private async _open(outcome: CloudProjectsLinkOutcome): Promise<void> {
		switch (outcome.kind) {
			case 'list':
				await this.viewsService.openView(CLOUD_PROJECTS_VIEW_ID, true);
				return;
			case 'project':
				if (outcome.shared) {
					this.cloudProjectsService.requestOpenSession({ project: outcome.project, sessionId: outcome.project.projectId, shared: true });
					return;
				}
				this.actionsService.recordOpened(outcome.project);
				this.cloudProjectsService.sections.find(section => section.id === TAB_SECTION_IDS[outcome.tab])?.open(outcome.project);
				return;
			case 'session': {
				const { confirmed } = await this.dialogService.confirm({
					message: localize('cloudProjects.link.openSession', "Open this session?"),
					detail: localize('cloudProjects.link.openSessionDetail', "A link asked to open a session of the project \"{0}\". Opening it only shows the conversation.", outcome.project.name),
					primaryButton: localize({ key: 'cloudProjects.link.open', comment: ['&& denotes a mnemonic'] }, "&&Open"),
				});
				if (confirmed) {
					this.cloudProjectsService.requestOpenSession({ project: outcome.project, sessionId: outcome.sessionId, title: outcome.title });
				}
				return;
			}
			case 'disabled':
				this.notificationService.info(localize('cloudProjects.link.disabled', "Cloud Projects is turned off, so this link was not opened."));
				return;
			case 'invalid':
				this.notificationService.warn(localize('cloudProjects.link.invalid', "This Cloud Projects link is not valid."));
				return;
			case 'notFound':
				this.notificationService.warn(outcome.activeOnly
					? localize('cloudProjects.link.notFoundActive', "This session was not found among your active sessions, or you don't have access to it.")
					: localize('cloudProjects.link.notFound', "The project or session in this link was not found, or you don't have access to it."));
				return;
			case 'notListed':
				this.notificationService.warn(localize('cloudProjects.link.notListed', "This project isn't in the list. Some projects shared with you may not be listed."));
				return;
			case 'unavailable':
				this.notificationService.warn(outcome.reason === 'failed'
					? localize('cloudProjects.link.unavailable', "Cloud Projects could not be loaded, so this link was not opened. Try again.")
					: outcome.reason === 'notAuthorized'
						? localize('cloudProjects.link.refused', "Your account was refused access to Cloud Projects, so this link was not opened.")
						: localize('cloudProjects.link.signIn', "Sign in to Cloud Projects to open this link."));
				return;
		}
	}
}
