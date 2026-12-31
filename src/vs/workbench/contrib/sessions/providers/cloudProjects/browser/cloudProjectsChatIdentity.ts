/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Event } from '../../../../../../base/common/event.js';
import { Disposable, DisposableMap } from '../../../../../../base/common/lifecycle.js';
import { URI } from '../../../../../../base/common/uri.js';
import { localize } from '../../../../../../nls.js';
import type { IChatWidget } from '../../../../chat/browser/chat.js';
import { CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, CLOUD_PROJECTS_WORKER_AGENT_ID } from '../common/cloudProjectsChat.js';

/** How a conversation is named in the chat surface. */
export interface ICloudProjectsChatIdentity {
	readonly id: string;
	readonly displayName: string;
	readonly inputPlaceholder: string;
}

export function getCloudProjectsChatIdentity(isWorker: boolean): ICloudProjectsChatIdentity {
	return isWorker
		? { id: CLOUD_PROJECTS_WORKER_AGENT_ID, displayName: localize('cloudProjects.chat.worker.displayName', "Project Worker"), inputPlaceholder: localize('cloudProjects.chat.worker.placeholder', "Chat with Project Worker") }
		: { id: CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE, displayName: localize('cloudProjects.chat.displayName', "Project Coordinator"), inputPlaceholder: localize('cloudProjects.chat.placeholder', "Chat with Project Coordinator") };
}

/** What the identity needs from the chat widgets. */
export type ICloudProjectsIdentityWidget = Pick<IChatWidget, 'viewModel' | 'onDidChangeViewModel' | 'lockedAgentId' | 'lockToCodingAgent' | 'setInputPlaceholder'>;
export interface ICloudProjectsIdentityWidgetService {
	getAllWidgets(): readonly ICloudProjectsIdentityWidget[];
	readonly onDidAddWidget: Event<ICloudProjectsIdentityWidget>;
	readonly onDidRemoveWidget: Event<ICloudProjectsIdentityWidget>;
}

/**
 * Coordinator and worker conversations share one session type, and the chat surface names a conversation after its
 * type. This gives each chat widget that shows a conversation the name of the agent it really talks to.
 */
export class CloudProjectsChatIdentity extends Disposable {

	private readonly _widgets = this._register(new DisposableMap<ICloudProjectsIdentityWidget>());

	constructor(
		private readonly _widgetService: ICloudProjectsIdentityWidgetService,
		/** Whether the conversation is a worker's; `undefined` when it isn't an open project conversation. */
		private readonly _isWorker: (sessionResource: URI) => boolean | undefined,
	) {
		super();
		for (const widget of this._widgetService.getAllWidgets()) {
			this._track(widget);
		}
		this._register(this._widgetService.onDidAddWidget(widget => this._track(widget)));
		this._register(this._widgetService.onDidRemoveWidget(widget => this._widgets.deleteAndDispose(widget)));
	}

	/** Names every widget again, for when it became known whether a conversation is a worker's. */
	update(): void {
		for (const widget of this._widgetService.getAllWidgets()) {
			this._apply(widget);
		}
	}

	private _track(widget: ICloudProjectsIdentityWidget): void {
		this._widgets.set(widget, widget.onDidChangeViewModel(() => this._apply(widget)));
		this._apply(widget);
	}

	private _apply(widget: ICloudProjectsIdentityWidget): void {
		const isWorker = widget.viewModel && this._isWorker(widget.viewModel.sessionResource);
		if (isWorker === undefined) {
			return;
		}
		const identity = getCloudProjectsChatIdentity(isWorker);
		if (widget.lockedAgentId !== identity.id) {
			widget.lockToCodingAgent(identity.id, identity.displayName, identity.id);
			widget.setInputPlaceholder(identity.inputPlaceholder);
		}
	}
}
