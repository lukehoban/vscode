/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Codicon } from '../../../../../base/common/codicons.js';
import { ThemeIcon } from '../../../../../base/common/themables.js';
import { localize } from '../../../../../nls.js';
import { EditorInputCapabilities, IUntypedEditorInput } from '../../../../../workbench/common/editor.js';
import { EditorInput } from '../../../../../workbench/common/editor/editorInput.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';

export type CloudProjectSettingsTarget =
	| { readonly kind: 'project'; readonly project: ICloudProject; readonly shared: boolean }
	| { readonly kind: 'account' };

/** The settings of one project, or the account-level Cloud Projects settings. */
export class CloudProjectSettingsEditorInput extends EditorInput {

	static readonly ID = 'sessions.input.cloudProjectSettings';

	readonly resource = undefined;

	constructor(readonly target: CloudProjectSettingsTarget) {
		super();
	}

	override get typeId(): string {
		return CloudProjectSettingsEditorInput.ID;
	}

	override get capabilities(): EditorInputCapabilities {
		return super.capabilities | EditorInputCapabilities.Singleton;
	}

	override copy(): CloudProjectSettingsEditorInput {
		return new CloudProjectSettingsEditorInput(this.target);
	}

	override getName(): string {
		return this.target.kind === 'project'
			? localize('cloudProjects.settings.editor.projectName', "{0} Settings", this.target.project.name)
			: localize('cloudProjects.settings.editor.accountName', "Cloud Projects Account Settings");
	}

	override getIcon(): ThemeIcon {
		return Codicon.settingsGear;
	}

	override matches(other: EditorInput | IUntypedEditorInput): boolean {
		if (super.matches(other)) {
			return true;
		}
		if (!(other instanceof CloudProjectSettingsEditorInput)) {
			return false;
		}
		return this.target.kind === 'project' && other.target.kind === 'project'
			? this.target.project.projectId === other.target.project.projectId
			: this.target.kind === other.target.kind;
	}
}
