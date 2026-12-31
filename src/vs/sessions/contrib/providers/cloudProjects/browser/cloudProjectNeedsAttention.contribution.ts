/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize, localize2 } from '../../../../../nls.js';
import { Action2, registerAction2 } from '../../../../../platform/actions/common/actions.js';
import * as dom from '../../../../../base/browser/dom.js';
import { IAccessibilityService } from '../../../../../platform/accessibility/common/accessibility.js';
import { ContextKeyExpr, IContextKeyService } from '../../../../../platform/contextkey/common/contextkey.js';
import { ServicesAccessor } from '../../../../../platform/instantiation/common/instantiation.js';
import { IQuickInputService, IQuickPickItem } from '../../../../../platform/quickinput/common/quickInput.js';
import { CLOUD_PROJECTS_ENABLED_SETTING } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { buildCloudProjectsNeedsAttention } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsNeedsAttention.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { CloudProjectInboxEditorInput } from './cloudProjectInboxEditor.js';
import { singleLine } from './cloudProjectInboxWorkersUtils.js';
import { CloudProjectsNeedsAttentionOpenContext, setCloudProjectsNeedsAttentionReturnFocus } from './cloudProjectNeedsAttentionAccessibilityHelp.js';

interface INeedsAttentionPick extends IQuickPickItem {
	readonly project: ICloudProject;
}

registerAction2(class ShowCloudProjectsNeedsAttentionAction extends Action2 {
	constructor() {
		super({
			id: 'sessions.cloudProjects.needsAttention',
			title: localize2('cloudProjects.needsAttention.command', "Show Cloud Projects Needing Attention"),
			category: localize2('cloudProjects.category', "Cloud Projects"),
			f1: true,
			precondition: ContextKeyExpr.equals(`config.${CLOUD_PROJECTS_ENABLED_SETTING}`, true),
		});
	}

	async run(accessor: ServicesAccessor): Promise<void> {
		await this._show(accessor);
	}

	private async _show(accessor: ServicesAccessor): Promise<void> {
		const service = accessor.get(ICloudProjectsService);
		const quickInput = accessor.get(IQuickInputService);
		const editorService = accessor.get(IEditorService);
		// Set only while a list is showing, so its help answers there and nowhere else.
		const accessibilityService = accessor.get(IAccessibilityService);
		const open = CloudProjectsNeedsAttentionOpenContext.bindTo(accessor.get(IContextKeyService));
		const pick = async <T extends IQuickPickItem>(items: T[], placeHolder: string): Promise<T | undefined> => {
			open.set(true);
			const previous = dom.getActiveElement();
			setCloudProjectsNeedsAttentionReturnFocus(dom.isHTMLElement(previous) ? previous : undefined);
			try {
				// With a screen reader the list stays open when its help takes focus (the default would close it), so closing the help returns to it.
				return await quickInput.pick(items, { placeHolder, ignoreFocusLost: accessibilityService.isScreenReaderOptimized() });
			} finally {
				open.reset();
				setCloudProjectsNeedsAttentionReturnFocus(undefined);
			}
		};
		if (service.model.state.kind !== 'ready') {
			await service.model.refresh({ showLoading: true });
		}
		const state = service.model.state;
		if (state.kind !== 'ready') {
			await pick([], localize('cloudProjects.needsAttention.projectsError', "Couldn't load your projects. Try again later."));
			return;
		}
		const projects = [...state.projects, ...state.shared];

		let result;
		try {
			result = buildCloudProjectsNeedsAttention(await service.data.getInboxSummary(), projects);
		} catch {
			await pick([], localize('cloudProjects.needsAttention.error', "Couldn't load what is waiting. Try again later."));
			return;
		}
		const picks: INeedsAttentionPick[] = result.rows.map(row => ({
			label: singleLine(row.project.name),
			description: localize('cloudProjects.needsAttention.open', "{0} waiting", row.open),
			detail: row.snoozed ? localize('cloudProjects.needsAttention.snoozed', "{0} snoozed", row.snoozed) : undefined,
			project: row.project,
		}));
		// Projects that are not in the loaded list make the list partial, so it never looks final.
		const placeHolder = result.unknownProjects
			? localize('cloudProjects.needsAttention.partial', "Some projects with waiting items are not shown, so this list is incomplete. Select a project to open its Inbox.")
			: picks.length ? localize('cloudProjects.needsAttention.select', "Select a project to open its Inbox") : localize('cloudProjects.needsAttention.none', "Nothing is waiting for you in any project.");
		const picked = await pick(picks, placeHolder);
		if (picked) {
			await editorService.openEditor(new CloudProjectInboxEditorInput(picked.project), { pinned: true });
		}
	}
});
