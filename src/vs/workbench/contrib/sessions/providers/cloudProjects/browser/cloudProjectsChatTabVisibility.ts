/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Event } from '../../../../../../base/common/event.js';
import { isEqual } from '../../../../../../base/common/resources.js';
import { URI } from '../../../../../../base/common/uri.js';
import { IChatWidget, IChatWidgetService } from '../../../../chat/browser/chat.js';

/** Tells whether a chat widget that shows this conversation is showing, and when that may have changed. */
export function createCloudProjectsTabVisibility(widgetService: IChatWidgetService, sessionResource: URI): { isVisible(): boolean; readonly onDidChange: Event<void> } {
	const shows = (widget: IChatWidget) => widget.viewModel !== undefined && isEqual(widget.viewModel.sessionResource, sessionResource);
	return {
		isVisible: () => widgetService.getAllWidgets().some(widget => widget.visible && shows(widget)),
		onDidChange: Event.map(Event.any(
			Event.filter(widgetService.onDidChangeWidgetVisibility, shows),
			Event.filter(widgetService.onDidAddWidget, shows),
		), () => undefined),
	};
}
