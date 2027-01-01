/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { timeout } from '../../../../../../base/common/async.js';
import { Emitter, Event } from '../../../../../../base/common/event.js';
import { constObservable } from '../../../../../../base/common/observable.js';
import { upcastPartial } from '../../../../../../base/test/common/mock.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../base/test/common/utils.js';
import { IConstructorSignature } from '../../../../../../platform/instantiation/common/instantiation.js';
import { IViewPaneOptions } from '../../../../../../workbench/browser/parts/views/viewPane.js';
import { IViewContainerModel, IViewDescriptorService, ViewContainer, ViewContainerLocation } from '../../../../../../workbench/common/views.js';
import { ICloudProjectsService } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { CloudProjectsModel, CloudProjectsViewState } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsModel.js';
import { IViewsService } from '../../../../../../workbench/services/views/common/viewsService.js';
import { workbenchInstantiationService } from '../../../../../../workbench/test/browser/workbenchTestServices.js';
import { findCloudProjectElements } from '../../browser/cloudProjectViewUtils.js';
import { ICloudProjectsActionsService } from '../../browser/cloudProjectsActionsService.js';
import { CloudProjectsInitialLoadContribution } from '../../browser/cloudProjectsInitialLoad.js';
import { ICloudProjectsInboxCountsService } from '../../browser/cloudProjectsInboxCounts.js';
import { CLOUD_PROJECTS_VIEW_ID, CloudProjectsViewPane } from '../../browser/cloudProjectsView.js';

suite('CloudProjectsInitialLoadContribution', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('loads the projects at startup only while Cloud Projects is on and the Projects view does not show', () => {
		const loads = (enabled: boolean, visibleViews: readonly string[]) => {
			const refreshes: unknown[] = [];
			new CloudProjectsInitialLoadContribution(
				upcastPartial<ICloudProjectsService>({ enabled, model: upcastPartial<CloudProjectsModel>({ refresh: async options => { refreshes.push(options); } }) }),
				upcastPartial<IViewsService>({ isViewVisible: id => visibleViews.includes(id) }),
			);
			return refreshes;
		};

		assert.deepStrictEqual({
			listHidden: loads(true, []),
			projectsCollapsed: loads(true, ['sessions.list']),
			projectsVisible: loads(true, [CLOUD_PROJECTS_VIEW_ID]),
			off: loads(false, []),
		}, {
			listHidden: [{ background: true }],
			projectsCollapsed: [{ background: true }],
			projectsVisible: [],
			off: [],
		});
	});
});

suite('CloudProjectsViewPane', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	test('shows the projects that load before the expanding view has its height on screen', async () => {
		const instantiationService = workbenchInstantiationService(undefined, store);
		const viewContainer = upcastPartial<ViewContainer>({ id: 'test.cloudProjects' });
		instantiationService.stub(IViewDescriptorService, upcastPartial<IViewDescriptorService>({
			onDidChangeLocation: Event.None,
			getViewLocationById: () => ViewContainerLocation.Sidebar,
			getViewContainerByViewId: () => viewContainer,
			getDefaultContainerById: () => viewContainer,
			getViewDescriptorById: () => null,
			getViewContainerModel: () => upcastPartial<IViewContainerModel>({ title: 'Test', onDidChangeContainerInfo: Event.None }),
		}));
		const onDidChange = store.add(new Emitter<void>());
		let state: CloudProjectsViewState = { kind: 'loading' };
		instantiationService.stub(ICloudProjectsService, upcastPartial<ICloudProjectsService>({
			model: upcastPartial<CloudProjectsModel>({ get state() { return state; }, onDidChange: onDidChange.event, refresh: async () => { } }),
			sections: [],
			onDidChangeSections: Event.None,
		}));
		instantiationService.stub(ICloudProjectsActionsService, upcastPartial<ICloudProjectsActionsService>({ onDidChangePins: Event.None, getPinState: () => ({ pinned: [], recent: [] }) }));

		instantiationService.stub(ICloudProjectsInboxCountsService, upcastPartial<ICloudProjectsInboxCountsService>({ counts: constObservable(new Map()), refresh: async () => { } }));

		const pane = store.add(instantiationService.createInstance(
			CloudProjectsViewPane as IConstructorSignature<CloudProjectsViewPane, [IViewPaneOptions]>,
			{ id: CLOUD_PROJECTS_VIEW_ID, title: 'Projects', expanded: false },
		));
		pane.render();
		pane.setExpanded(true);
		pane.orthogonalSize = 300;
		// The element stays out of the document, so measuring it gives no height, as in the first frames of the expand animation.
		pane.layout(400);

		state = { kind: 'ready', projects: [upcastPartial<ICloudProject>({ projectId: 'p1', name: 'Sample' })], shared: [], sharedUnavailable: false, sharedTruncated: false, writable: true };
		onDidChange.fire();
		await timeout(20);

		assert.deepStrictEqual(
			findCloudProjectElements(pane.element, element => element.classList.contains('monaco-list-row')).map(row => row.textContent),
			['My Projects'],
		);
	});
});
