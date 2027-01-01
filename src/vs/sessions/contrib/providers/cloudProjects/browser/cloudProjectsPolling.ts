/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { IntervalTimer } from '../../../../../base/common/async.js';
import { Disposable } from '../../../../../base/common/lifecycle.js';

/**
 * Whether a view is worth refreshing in the background: its window is visible and focused and the view itself
 * is shown, not behind another editor tab or in a closed part. Views read again when they become active.
 */
export function isCloudProjectsViewActive(element: HTMLElement): boolean {
	const targetDocument = dom.getWindow(element).document;
	return !targetDocument.hidden && targetDocument.hasFocus() && element.isConnected && element.getClientRects().length > 0;
}

/**
 * Runs `poll` on an interval while the view is active and once more whenever the window regains focus,
 * so a view that stopped polling catches up as soon as it is looked at again.
 */
export class CloudProjectsPolling extends Disposable {

	constructor(element: HTMLElement, intervalMs: number, poll: () => void) {
		super();
		const timer = this._register(new IntervalTimer());
		timer.cancelAndSet(() => {
			if (isCloudProjectsViewActive(element)) {
				poll();
			}
		}, intervalMs);
		this._register(dom.addDisposableListener(dom.getWindow(element), dom.EventType.FOCUS, () => {
			if (isCloudProjectsViewActive(element)) {
				poll();
			}
		}));
	}
}
