/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { Emitter, Event } from '../../../../../../base/common/event.js';
import { toDisposable } from '../../../../../../base/common/lifecycle.js';
import { mock, upcastPartial } from '../../../../../../base/test/common/mock.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../base/test/common/utils.js';
import { ConfigurationTarget, IConfigurationChangeEvent } from '../../../../../../platform/configuration/common/configuration.js';
import { TestConfigurationService } from '../../../../../../platform/configuration/test/common/testConfigurationService.js';
import { SyncDescriptor } from '../../../../../../platform/instantiation/common/descriptors.js';
import { Registry } from '../../../../../../platform/registry/common/platform.js';
import { ViewPaneContainer } from '../../../../../../workbench/browser/parts/views/viewPaneContainer.js';
import { Extensions, IViewContainerModel, IViewContainersRegistry, IViewDescriptor, IViewDescriptorService, ViewContainerLocation } from '../../../../../../workbench/common/views.js';
import { ISessionsListModelService } from '../../../../../../workbench/contrib/sessions/browser/sessionsListModelService.js';
import { CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING, CLOUD_PROJECTS_SESSIONS_PROVIDER_ID } from '../../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { ISessionsManagementService } from '../../../../../../workbench/contrib/sessions/common/sessionsManagement.js';
import { ICloudProjectsService } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ISession } from '../../../../../../workbench/services/sessions/common/session.js';
import { CloudProjectsListVisibilityContribution } from '../../browser/cloudProjectsListVisibility.js';
import { CLOUD_PROJECTS_SESSIONS_CONTAINER_ID, CLOUD_PROJECTS_VIEW_ID } from '../../browser/cloudProjectsView.js';

suite('Cloud Projects in the Sessions list', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	test('coordinator chats are left out only while the Projects section can show them', async () => {
		const registry = Registry.as<IViewContainersRegistry>(Extensions.ViewContainersRegistry);
		if (!registry.get(CLOUD_PROJECTS_SESSIONS_CONTAINER_ID)) {
			const container = registry.registerViewContainer({ id: CLOUD_PROJECTS_SESSIONS_CONTAINER_ID, title: { value: 'Sessions', original: 'Sessions' }, ctorDescriptor: new SyncDescriptor(ViewPaneContainer) }, ViewContainerLocation.Sidebar, { doNotRegisterOpenCommand: true });
			store.add(toDisposable(() => registry.deregisterViewContainer(container)));
		}
		const coordinator = upcastPartial<ISession>({ sessionId: 'coordinator', providerId: CLOUD_PROJECTS_SESSIONS_PROVIDER_ID });
		const other = upcastPartial<ISession>({ sessionId: 'other', providerId: 'local' });
		const configuration = new TestConfigurationService({ [CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING]: false });
		const modelChange = store.add(new Emitter<void>());
		const viewsChange = store.add(new Emitter<[]>());
		let kind: ICloudProjectsService['model']['state']['kind'] = 'ready';
		let visibleViews: IViewDescriptor[] = [upcastPartial<IViewDescriptor>({ id: CLOUD_PROJECTS_VIEW_ID })];
		const holds = new Set<readonly ISession[]>();
		let releasedTooEarly = false;
		store.add(new CloudProjectsListVisibilityContribution(
			configuration,
			new class extends mock<ICloudProjectsService>() {
				override readonly enabled = true;
				override readonly onDidChangeEnabled = Event.None;
				override readonly model = new class extends mock<ICloudProjectsService['model']>() {
					override readonly onDidChange = modelChange.event;
					override get state() { return upcastPartial<ICloudProjectsService['model']['state']>({ kind }) as ICloudProjectsService['model']['state']; }
				} as ICloudProjectsService['model'];
			},
			new class extends mock<ISessionsManagementService>() {
				override readonly onDidChangeSessions = Event.None;
				override getSessions() { return [coordinator, other]; }
			},
			new class extends mock<ISessionsListModelService>() {
				override hideSessionsProvisionally(sessions: readonly ISession[]) {
					holds.add(sessions);
					return toDisposable(() => { holds.delete(sessions); releasedTooEarly ||= kind === 'loading'; });
				}
			},
			new class extends mock<IViewDescriptorService>() {
				override getViewContainerModel() {
					return new class extends mock<IViewContainerModel>() {
						override get visibleViewDescriptors() { return visibleViews; }
						override readonly onDidAddVisibleViewDescriptors = viewsChange.event;
						override readonly onDidRemoveVisibleViewDescriptors = viewsChange.event;
					};
				}
			},
		));
		const hidden = () => [...holds].flat().map(session => session.sessionId);
		const setFlat = async (value: boolean) => {
			await configuration.setUserConfiguration(CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING, value);
			configuration.onDidChangeConfigurationEmitter.fire(upcastPartial<IConfigurationChangeEvent>({ source: ConfigurationTarget.USER, affectsConfiguration: () => true }));
		};
		const setKind = (value: typeof kind) => { kind = value; modelChange.fire(); };
		const setViews = (value: IViewDescriptor[]) => { visibleViews = value; viewsChange.fire([]); };

		const actual: Record<string, string[]> = { tree: hidden() };
		await setFlat(true);
		actual.flat = hidden();
		setKind('loading');
		actual.loading = hidden();
		setKind('error');
		actual.error = hidden();
		setKind('ready');
		const views = visibleViews;
		setViews([]);
		actual.viewHidden = hidden();
		setViews(views);
		actual.viewShown = hidden();
		await setFlat(false);
		actual.treeAgain = hidden();

		assert.deepStrictEqual({ ...actual, releasedTooEarly }, {
			tree: [], flat: ['coordinator'], loading: ['coordinator'], error: [], viewHidden: [], viewShown: ['coordinator'], treeAgain: [], releasedTooEarly: false,
		});
	});
});
