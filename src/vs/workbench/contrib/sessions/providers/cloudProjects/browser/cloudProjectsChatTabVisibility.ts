/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable, DisposableMap, IDisposable } from '../../../../../../base/common/lifecycle.js';
import { isEqual } from '../../../../../../base/common/resources.js';
import { URI } from '../../../../../../base/common/uri.js';
import type { IChatWidget, IChatWidgetService } from '../../../../chat/browser/chat.js';

/** What the tab visibility needs from the chat widgets. */
export type ICloudProjectsTabWidget = Pick<IChatWidget, 'visible' | 'viewModel' | 'onDidChangeViewModel'>;
export interface ICloudProjectsTabWidgetService {
	getAllWidgets(): readonly ICloudProjectsTabWidget[];
	readonly onDidAddWidget: Event<ICloudProjectsTabWidget>;
	readonly onDidChangeWidgetVisibility: Event<ICloudProjectsTabWidget>;
}

export interface ICloudProjectsTabVisibility extends IDisposable {
	isVisible(): boolean;
	readonly onDidChange: Event<void>;
}

/**
 * Tells whether a chat widget that shows this conversation is showing, and when that may have
 * changed. A widget gets its view model after it is added and may be reused for another
 * conversation, so view model changes are followed as well.
 */
export function createCloudProjectsTabVisibility(widgetService: IChatWidgetService | ICloudProjectsTabWidgetService, sessionResource: URI): ICloudProjectsTabVisibility {
	return new CloudProjectsTabVisibility(widgetService as ICloudProjectsTabWidgetService, sessionResource);
}

class CloudProjectsTabVisibility extends Disposable implements ICloudProjectsTabVisibility {

	private readonly _onDidChange = this._register(new Emitter<void>());
	readonly onDidChange = this._onDidChange.event;
	private readonly _widgets = this._register(new DisposableMap<ICloudProjectsTabWidget>());

	constructor(private readonly _widgetService: ICloudProjectsTabWidgetService, private readonly _sessionResource: URI) {
		super();
		for (const widget of this._widgetService.getAllWidgets()) {
			this._track(widget);
		}
		this._register(this._widgetService.onDidAddWidget(widget => {
			this._track(widget);
			this._onDidChange.fire();
		}));
		this._register(this._widgetService.onDidChangeWidgetVisibility(widget => {
			if (this._shows(widget)) {
				this._onDidChange.fire();
			}
		}));
	}

	isVisible(): boolean {
		return this._widgetService.getAllWidgets().some(widget => widget.visible && this._shows(widget));
	}

	private _shows(widget: ICloudProjectsTabWidget): boolean {
		return widget.viewModel !== undefined && isEqual(widget.viewModel.sessionResource, this._sessionResource);
	}

	private _track(widget: ICloudProjectsTabWidget): void {
		this._widgets.set(widget, widget.onDidChangeViewModel(e => {
			const involved = (resource: URI | undefined) => !!resource && isEqual(resource, this._sessionResource);
			if (involved(e.previousSessionResource) || involved(e.currentSessionResource)) {
				this._onDidChange.fire();
			}
		}));
	}
}
