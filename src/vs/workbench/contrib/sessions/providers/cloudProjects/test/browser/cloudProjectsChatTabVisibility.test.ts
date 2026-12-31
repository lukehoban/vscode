/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { Emitter } from '../../../../../../../base/common/event.js';
import { URI } from '../../../../../../../base/common/uri.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { createCloudProjectsTabVisibility, ICloudProjectsTabWidget } from '../../browser/cloudProjectsChatTabVisibility.js';

suite('Cloud Projects chat tab visibility', () => {

	ensureNoDisposablesAreLeakedInTestSuite();

	test('tab visibility follows a widget that gets its view model later or is reused', () => {
		const resource = URI.parse('cloud-projects:/a');
		const added = new Emitter<ICloudProjectsTabWidget>();
		const changed = new Emitter<ICloudProjectsTabWidget>();
		const viewModelChanged = new Emitter<{ previousSessionResource: URI | undefined; currentSessionResource: URI | undefined }>();
		const widget = { visible: true, viewModel: undefined as { sessionResource: URI } | undefined, onDidChangeViewModel: viewModelChanged.event } as unknown as ICloudProjectsTabWidget;
		const visibility = createCloudProjectsTabVisibility({ getAllWidgets: () => [widget], onDidAddWidget: added.event, onDidChangeWidgetVisibility: changed.event }, resource);
		let fired = 0;
		const subscription = visibility.onDidChange(() => fired++);
		const states = [visibility.isVisible()];
		(widget as { viewModel: unknown }).viewModel = { sessionResource: resource };
		viewModelChanged.fire({ previousSessionResource: undefined, currentSessionResource: resource });
		states.push(visibility.isVisible());
		(widget as { viewModel: unknown }).viewModel = { sessionResource: URI.parse('cloud-projects:/b') };
		viewModelChanged.fire({ previousSessionResource: resource, currentSessionResource: URI.parse('cloud-projects:/b') });
		states.push(visibility.isVisible());
		assert.deepStrictEqual({ states, fired }, { states: [false, true, false], fired: 2 });
		subscription.dispose();
		visibility.dispose();
		added.dispose();
		changed.dispose();
		viewModelChanged.dispose();
	});
});
