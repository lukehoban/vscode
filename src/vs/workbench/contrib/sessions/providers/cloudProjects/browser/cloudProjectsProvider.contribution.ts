/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectsChat.css';
import { Disposable, DisposableStore, MutableDisposable } from '../../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../../nls.js';
import { MenuId, MenuRegistry } from '../../../../../../platform/actions/common/actions.js';
import { ContextKeyExpr } from '../../../../../../platform/contextkey/common/contextkey.js';
import { registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../common/contributions.js';
import { ChatSessionPrimaryPickerAction } from '../../../../chat/browser/actions/chatExecuteActions.js';
import { ChatContextKeys } from '../../../../chat/common/actions/chatContextKeys.js';
import { ISessionsProvidersService } from '../../../browser/sessionsProvidersService.js';
import { SessionUsesExperimentalComposerLayoutContext } from '../../../common/contextkeys.js';
import { CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE } from '../common/cloudProjectsChat.js';
import { ICloudProjectsService } from './cloudProjectsService.js';
import { CloudProjectsSessionsProvider } from './cloudProjectsSessionsProvider.js';

/** Registers the Cloud Projects sessions provider while Cloud Projects is turned on; while off, nothing is registered. */
export class CloudProjectsProviderContribution extends Disposable {

	static readonly ID = 'workbench.contrib.sessions.cloudProjectsProvider';

	private readonly _registration = this._register(new MutableDisposable());

	constructor(
		@ICloudProjectsService private readonly cloudProjectsService: ICloudProjectsService,
		@ISessionsProvidersService private readonly sessionsProvidersService: ISessionsProvidersService,
	) {
		super();
		this._update();
		this._register(this.cloudProjectsService.onDidChangeEnabled(() => this._update()));
	}

	private _update(): void {
		if (!this.cloudProjectsService.enabled) {
			this._registration.clear();
		} else if (!this._registration.value) {
			const store = new DisposableStore();
			this._registration.value = store;
			const provider = store.add(new CloudProjectsSessionsProvider(this.cloudProjectsService.model));
			store.add(this.sessionsProvidersService.registerProvider(provider));
			// The composer of the main chat area has no secondary toolbar, which is where a chat tab shows the model and effort
			// pickers, so they go on its primary toolbar. The layout key is only set there, so no chat shows them twice.
			store.add(MenuRegistry.appendMenuItem(MenuId.ChatInput, {
				command: { id: ChatSessionPrimaryPickerAction.ID, title: localize('cloudProjects.modelPicker.title', "Choose Model and Reasoning Effort") },
				group: 'navigation',
				order: 4,
				when: ContextKeyExpr.and(
					ChatContextKeys.enabled,
					ChatContextKeys.chatSessionHasModels,
					ChatContextKeys.chatSessionType.isEqualTo(CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE),
					ChatContextKeys.lockedToCodingAgent,
					SessionUsesExperimentalComposerLayoutContext,
				),
			}));
		}
	}
}

registerWorkbenchContribution2(CloudProjectsProviderContribution.ID, CloudProjectsProviderContribution, WorkbenchPhase.AfterRestored);
