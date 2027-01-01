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
import { ICloudProjectPage } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsPages.js';

export type CloudProjectSettingsTarget =
	| { readonly kind: 'project'; readonly project: ICloudProject; readonly shared: boolean }
	| { readonly kind: 'account' };

/** The settings of one project, or the account-level Cloud Projects settings. */
export class CloudProjectSettingsEditorInput extends EditorInput implements ICloudProjectPage {

	static readonly ID = 'sessions.input.cloudProjectSettings';

	readonly resource = undefined;
	readonly sectionId = 'settings';
	private _projectName: string | undefined;
	private _showProjectName = false;

	constructor(readonly target: CloudProjectSettingsTarget) {
		super();
		this._projectName = target.kind === 'project' ? target.project.name : undefined;
	}

	/** The project the settings belong to, or `undefined` for the account settings. */
	get projectId(): string | undefined { return this.target.kind === 'project' ? this.target.project.projectId : undefined; }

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
		if (this._projectName === undefined) {
			return localize('cloudProjects.settings.editor.accountShortName', "Account Settings");
		}
		return this._showProjectName ? this.getTitle() : localize('cloudProjects.settings.editor.shortName', "Settings");
	}

	override getDescription(): string | undefined {
		return this._projectName;
	}

	override getTitle(): string {
		return this._projectName === undefined
			? localize('cloudProjects.settings.editor.accountName', "Cloud Projects Account Settings")
			: localize('cloudProjects.settings.editor.title', "Settings - {0}", this._projectName);
	}

	/** Takes over the current name of the project, and whether the tab must show it. */
	updateLabel(projectName: string | undefined, showProjectName: boolean): void {
		const name = projectName ?? this._projectName;
		if (name !== this._projectName || showProjectName !== this._showProjectName) {
			this._projectName = name;
			this._showProjectName = showProjectName;
			this._onDidChangeLabel.fire();
		}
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
