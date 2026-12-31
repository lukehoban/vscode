/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { Emitter } from '../../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../../base/common/lifecycle.js';
import { upcastPartial } from '../../../../../../../base/test/common/mock.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { MenuId, registerAction2 } from '../../../../../../../platform/actions/common/actions.js';
import { MenuService } from '../../../../../../../platform/actions/common/menuService.js';
import { NullCommandService } from '../../../../../../../platform/commands/test/common/nullCommandService.js';
import { TestConfigurationService } from '../../../../../../../platform/configuration/test/common/testConfigurationService.js';
import { ContextKeyService } from '../../../../../../../platform/contextkey/browser/contextKeyService.js';
import { MockKeybindingService } from '../../../../../../../platform/keybinding/test/common/mockKeybindingService.js';
import { InMemoryStorageService } from '../../../../../../../platform/storage/common/storage.js';
import { ChatSessionPrimaryPickerAction } from '../../../../../chat/browser/actions/chatExecuteActions.js';
import { ChatContextKeys } from '../../../../../chat/common/actions/chatContextKeys.js';
import { ISessionsProvidersService } from '../../../../browser/sessionsProvidersService.js';
import { SessionUsesExperimentalComposerLayoutContext } from '../../../../common/contextkeys.js';
import { CloudProjectsProviderContribution } from '../../browser/cloudProjectsProvider.contribution.js';
import { ICloudProjectsService } from '../../browser/cloudProjectsService.js';
import { CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE } from '../../common/cloudProjectsChat.js';
import { ICloudProjectsManagement } from '../../common/cloudProjectsManagement.js';
import { CloudProjectsModel } from '../../common/cloudProjectsModel.js';

suite('Cloud Projects provider contribution', () => {

	const store = ensureNoDisposablesAreLeakedInTestSuite();

	test('a coordinator\'s model picker is on one toolbar: the primary one in the main chat area, the secondary one in a chat tab', () => {
		let enabled = true;
		const onDidChangeEnabled = store.add(new Emitter<void>());
		const model = store.add(new CloudProjectsModel(() => upcastPartial<ICloudProjectsManagement>({})));
		store.add(registerAction2(ChatSessionPrimaryPickerAction));
		store.add(new CloudProjectsProviderContribution(
			upcastPartial<ICloudProjectsService>({ model, get enabled() { return enabled; }, onDidChangeEnabled: onDidChangeEnabled.event }),
			upcastPartial<ISessionsProvidersService>({ registerProvider: () => Disposable.None }),
		));

		const contextKeyService = store.add(new ContextKeyService(new TestConfigurationService()));
		ChatContextKeys.enabled.bindTo(contextKeyService).set(true);
		ChatContextKeys.lockedToCodingAgent.bindTo(contextKeyService).set(true);
		const menuService = store.add(new MenuService(NullCommandService, new MockKeybindingService(), store.add(new InMemoryStorageService())));
		const pickersOf = (menuId: MenuId) => menuService.getMenuActions(menuId, contextKeyService)
			.flatMap(([, actions]) => actions)
			.filter(action => action.id === ChatSessionPrimaryPickerAction.ID).length;
		const pickers = (options: { mainArea: boolean; sessionType?: string; hasModels?: boolean }) => {
			SessionUsesExperimentalComposerLayoutContext.bindTo(contextKeyService).set(options.mainArea);
			ChatContextKeys.chatSessionType.bindTo(contextKeyService).set(options.sessionType ?? CLOUD_PROJECTS_COORDINATOR_SESSION_TYPE);
			ChatContextKeys.chatSessionHasModels.bindTo(contextKeyService).set(options.hasModels ?? true);
			// The main chat area renders no secondary toolbar.
			return { primary: pickersOf(MenuId.ChatInput), secondary: options.mainArea ? 0 : pickersOf(MenuId.ChatInputSecondary) };
		};

		const actual = {
			mainArea: pickers({ mainArea: true }),
			tab: pickers({ mainArea: false }),
			mainAreaWithoutChoices: pickers({ mainArea: true, hasModels: false }),
			mainAreaOfOtherType: pickers({ mainArea: true, sessionType: 'other' }),
			mainAreaWhenTurnedOff: (() => {
				enabled = false;
				onDidChangeEnabled.fire();
				return pickers({ mainArea: true });
			})(),
		};

		assert.deepStrictEqual(actual, {
			mainArea: { primary: 1, secondary: 0 },
			tab: { primary: 0, secondary: 1 },
			mainAreaWithoutChoices: { primary: 0, secondary: 0 },
			mainAreaOfOtherType: { primary: 0, secondary: 0 },
			mainAreaWhenTurnedOff: { primary: 0, secondary: 0 },
		});
	});
});
