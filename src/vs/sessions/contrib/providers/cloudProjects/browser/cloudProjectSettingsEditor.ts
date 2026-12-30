/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectSettings.css';
import * as dom from '../../../../../base/browser/dom.js';
import { Button } from '../../../../../base/browser/ui/button/button.js';
import { InputBox } from '../../../../../base/browser/ui/inputbox/inputBox.js';
import { SelectBox } from '../../../../../base/browser/ui/selectBox/selectBox.js';
import { CancellationToken } from '../../../../../base/common/cancellation.js';
import { Codicon } from '../../../../../base/common/codicons.js';
import { DisposableStore } from '../../../../../base/common/lifecycle.js';
import { ThemeIcon } from '../../../../../base/common/themables.js';
import { localize } from '../../../../../nls.js';
import { IContextViewService } from '../../../../../platform/contextview/browser/contextView.js';
import { IDialogService } from '../../../../../platform/dialogs/common/dialogs.js';
import { IEditorOptions } from '../../../../../platform/editor/common/editor.js';
import { INotificationService } from '../../../../../platform/notification/common/notification.js';
import { IStorageService } from '../../../../../platform/storage/common/storage.js';
import { ITelemetryService } from '../../../../../platform/telemetry/common/telemetry.js';
import { defaultButtonStyles, defaultInputBoxStyles, defaultSelectBoxStyles } from '../../../../../platform/theme/browser/defaultStyles.js';
import { IThemeService } from '../../../../../platform/theme/common/themeService.js';
import { EditorPane } from '../../../../../workbench/browser/parts/editor/editorPane.js';
import { IEditorOpenContext } from '../../../../../workbench/common/editor.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { ICloudProjectSettingsData, CloudProjectSettingsModel, CloudProjectSettingsWriteOutcome, CloudProjectsAccountSettingsModel, cloudProjectAutonomyChoices, CLOUD_PROJECT_MEMORY_MAX_LENGTH, CloudProjectsSettingsFailure } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsSettingsModel.js';
import { CloudProjectAutonomy } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsManagement.js';
import { IEditorGroup } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { ICloudProjectsActionsService } from './cloudProjectsActionsService.js';
import { CloudProjectSettingsEditorInput } from './cloudProjectSettingsEditorInput.js';
import { createCloudProjectsWriteUi } from './cloudProjectsWriteUi.js';

function autonomyLabel(autonomy: string): string {
	switch (autonomy) {
		case CloudProjectAutonomy.Supervised: return localize('cloudProjects.settings.autonomy.supervised', "Supervised");
		case CloudProjectAutonomy.Balanced: return localize('cloudProjects.settings.autonomy.balanced', "Balanced");
		case CloudProjectAutonomy.Autonomous: return localize('cloudProjects.settings.autonomy.autonomous', "Autonomous");
		default: return autonomy;
	}
}

/** The line shown after a change, or `undefined` when the notification already says everything. */
function describeOutcome(outcome: CloudProjectSettingsWriteOutcome): string | undefined {
	switch (outcome) {
		case 'succeeded': return localize('cloudProjects.settings.saved', "Saved.");
		case 'conflict': return localize('cloudProjects.settings.conflict', "Not saved because it changed elsewhere. The latest values are shown; make the change again if it is still needed.");
		case 'unknown': return localize('cloudProjects.settings.unknown', "The change may or may not have been applied. The latest values are shown.");
		case 'failed':
		case 'gone': return localize('cloudProjects.settings.notSaved', "Not saved.");
		default: return undefined;
	}
}

/** Presents the settings of one project, or the account-level settings, from their models. */
export class CloudProjectSettingsEditor extends EditorPane {

	static readonly ID = 'sessions.editor.cloudProjectSettings';

	private _root: HTMLElement | undefined;
	private readonly _inputStore = this._register(new DisposableStore());
	private readonly _content = this._register(new DisposableStore());
	private _projectModel: CloudProjectSettingsModel | undefined;
	private _accountModel: CloudProjectsAccountSettingsModel | undefined;
	private _shared = false;
	private _status: string | undefined;
	private _memoryDraft: string | undefined;
	private _workerLimitDraft: string | undefined;

	constructor(
		group: IEditorGroup,
		@ITelemetryService telemetryService: ITelemetryService,
		@IThemeService themeService: IThemeService,
		@IStorageService storageService: IStorageService,
		@IContextViewService private readonly contextViewService: IContextViewService,
		@IDialogService private readonly dialogService: IDialogService,
		@INotificationService private readonly notificationService: INotificationService,
		@IEditorService private readonly editorService: IEditorService,
		@ICloudProjectsService private readonly cloudProjectsService: ICloudProjectsService,
		@ICloudProjectsActionsService private readonly actionsService: ICloudProjectsActionsService,
	) {
		super(CloudProjectSettingsEditor.ID, group, telemetryService, themeService, storageService);
	}

	protected override createEditor(parent: HTMLElement): void {
		this._root = dom.append(parent, dom.$('.cloud-project-settings'));
	}

	override async setInput(input: CloudProjectSettingsEditorInput, options: IEditorOptions | undefined, context: IEditorOpenContext, token: CancellationToken): Promise<void> {
		await super.setInput(input, options, context, token);
		if (token.isCancellationRequested) {
			return;
		}
		this._inputStore.clear();
		this._status = undefined;
		this._memoryDraft = undefined;
		this._workerLimitDraft = undefined;
		this._projectModel = this._accountModel = undefined;

		const data = this.cloudProjectsService.data;
		const ui = createCloudProjectsWriteUi(this.dialogService, this.notificationService);
		const target = input.target;
		const writable = this.cloudProjectsService.model.writable;
		if (target.kind === 'project') {
			this._shared = target.shared;
			const model = this._projectModel = this._inputStore.add(new CloudProjectSettingsModel({ projectId: target.project.projectId, writable: writable && !target.shared }, data, ui));
			this._inputStore.add(model.onDidChange(() => this._render()));
		} else {
			const model = this._accountModel = this._inputStore.add(new CloudProjectsAccountSettingsModel(writable, data, ui));
			this._inputStore.add(model.onDidChange(() => this._render()));
		}
		this._render();
		void this._reload(true);
	}

	override clearInput(): void {
		this._inputStore.clear();
		this._content.clear();
		this._projectModel = this._accountModel = undefined;
		super.clearInput();
	}

	override layout(dimension: dom.Dimension): void {
		if (this._root) {
			this._root.style.height = `${dimension.height}px`;
		}
	}

	private _reload(showLoading: boolean): Promise<void> {
		return (this._projectModel ?? this._accountModel)?.load({ showLoading }) ?? Promise.resolve();
	}

	private _currentProject(): ICloudProject | undefined {
		const target = (this.input as CloudProjectSettingsEditorInput | undefined)?.target;
		if (target?.kind !== 'project') {
			return undefined;
		}
		const state = this.cloudProjectsService.model.state;
		const all = state.kind === 'ready' ? [...state.projects, ...state.shared] : [];
		return all.find(project => project.projectId === target.project.projectId) ?? target.project;
	}

	private _render(): void {
		if (!this._root) {
			return;
		}
		this._content.clear();
		dom.clearNode(this._root);
		const page = dom.append(this._root, dom.$('.cloud-project-settings-page'));

		const header = dom.append(page, dom.$('.header'));
		const title = dom.append(header, dom.$('h1'));
		const project = this._currentProject();
		title.textContent = project
			? localize('cloudProjects.settings.projectTitle', "{0} Settings", project.name)
			: localize('cloudProjects.settings.accountTitle', "Cloud Projects Account Settings");
		const refresh = this._button(header, localize('cloudProjects.settings.refresh', "Refresh"), () => this._reload(false), { secondary: true, icon: Codicon.refresh });
		refresh.enabled = !(this._projectModel?.busy || this._accountModel?.busy);

		const status = dom.append(page, dom.$('.status'));
		status.setAttribute('role', 'status');
		status.textContent = this._status ?? '';

		if (this._projectModel) {
			this._renderProject(page, this._projectModel, project);
		} else if (this._accountModel) {
			this._renderAccount(page, this._accountModel);
		}
	}

	//#region Project

	private _renderProject(page: HTMLElement, model: CloudProjectSettingsModel, project: ICloudProject | undefined): void {
		if (!model.writable) {
			this._notice(page, this._shared
				? localize('cloudProjects.settings.sharedReadOnly', "This project is shared with you. Its settings are read-only.")
				: localize('cloudProjects.settings.readOnly', "Your account can't change Cloud Projects. The settings are read-only."));
		}
		const state = model.state;
		if (state.kind !== 'ready') {
			this._renderState(page, state, () => this._reload(true));
			return;
		}
		const { data } = state;
		const busy = model.busy;
		const editable = model.writable && !busy;

		this._renderStop(page, model, data, editable);
		this._renderWorkerLimit(page, model, data, editable);
		this._renderAutonomy(page, model, data, editable);
		this._renderMemory(page, model, data, editable);

		if (model.writable && project) {
			const appearance = this._section(page, localize('cloudProjects.settings.appearance', "Appearance"), localize('cloudProjects.settings.appearance.description', "The icon and color shown for the project."));
			this._button(appearance, localize('cloudProjects.settings.appearance.change', "Change Icon and Color…"), async () => {
				await this.actionsService.changeAppearance(project);
				this._render();
			}, { secondary: true, enabled: editable });

			const danger = this._section(page, localize('cloudProjects.settings.danger', "Danger Zone"), localize('cloudProjects.settings.danger.description', "Deleting the project also deletes its coordinator and sessions. This can't be undone."), 'danger');
			this._button(danger, localize('cloudProjects.settings.delete', "Delete Project…"), async () => {
				await this.actionsService.deleteProject(project);
				const index = this.cloudProjectsService.model.state;
				if (this.input && index.kind === 'ready' && !index.projects.some(candidate => candidate.projectId === project.projectId)) {
					await this.editorService.closeEditor({ editor: this.input, groupId: this.group.id });
				}
			}, { secondary: true, enabled: editable });
		}
	}

	private _renderStop(page: HTMLElement, model: CloudProjectSettingsModel, data: ICloudProjectSettingsData, editable: boolean): void {
		const section = this._section(page, localize('cloudProjects.settings.stop', "Stop and Resume"), data.stopped
			? localize('cloudProjects.settings.stopped', "The project is stopped. New commands are held and automations are paused.")
			: localize('cloudProjects.settings.running', "The project is running. Stopping it holds new commands, pauses automations and cancels running turns."));
		if (data.stopIncomplete) {
			this._notice(section, localize('cloudProjects.settings.stopIncomplete', "The last stop did not finish. Stop again to send the same request once more."), true);
		}
		if (data.stopped) {
			this._button(section, localize('cloudProjects.settings.resume', "Resume Project"), () => this._run(model.resume()), { enabled: editable });
		} else {
			this._button(section, data.stopIncomplete ? localize('cloudProjects.settings.stopAgain', "Stop Again") : localize('cloudProjects.settings.stopButton', "Stop Project"), () => this._run(model.stop()), { secondary: true, enabled: editable });
		}
	}

	private _renderWorkerLimit(page: HTMLElement, model: CloudProjectSettingsModel, data: ICloudProjectSettingsData, editable: boolean): void {
		const max = data.workerLimit.maxWorkerLimit;
		const section = this._section(page, localize('cloudProjects.settings.workerLimit', "Worker Limit"), max !== undefined
			? localize('cloudProjects.settings.workerLimit.descriptionMax', "How many workers can run at once, up to {0}.", max)
			: localize('cloudProjects.settings.workerLimit.description', "How many workers can run at once."));
		const row = dom.append(section, dom.$('.row'));
		const current = data.workerLimit.workerLimit;
		const input = this._content.add(new InputBox(row, this.contextViewService, { ariaLabel: localize('cloudProjects.settings.workerLimit.label', "Worker limit"), type: 'number', inputBoxStyles: defaultInputBoxStyles }));
		input.value = this._workerLimitDraft ?? (current !== undefined ? String(current) : '');
		const error = dom.$('.error');
		const save = this._button(row, localize('cloudProjects.settings.save', "Save"), () => {
			const value = Number(input.value);
			return this._run(model.setWorkerLimit(value)).then(outcome => {
				if (outcome === 'succeeded') {
					this._workerLimitDraft = undefined;
				}
			});
		}, { enabled: false });
		const update = () => {
			const text = input.value.trim();
			this._workerLimitDraft = text === String(current) ? undefined : text;
			const message = text === '' ? undefined : model.validateWorkerLimit(Number(text));
			error.textContent = message ?? '';
			save.enabled = editable && text !== '' && !message && Number(text) !== current;
		};
		this._content.add(input.onDidChange(update));
		section.appendChild(error);
		update();
		if (!editable) {
			input.disable();
		}
	}

	private _renderAutonomy(page: HTMLElement, model: CloudProjectSettingsModel, data: ICloudProjectSettingsData, editable: boolean): void {
		const section = this._section(page, localize('cloudProjects.settings.autonomy', "Autonomy"), localize('cloudProjects.settings.autonomy.description', "How much the coordinator may do in each repository without asking."));
		if (!data.settings.repositories.length) {
			dom.append(section, dom.$('.muted')).textContent = localize('cloudProjects.settings.autonomy.none', "No repositories.");
			return;
		}
		for (const repository of data.settings.repositories) {
			const row = dom.append(section, dom.$('.row'));
			const name = dom.append(row, dom.$('.name'));
			name.textContent = repository.fullName ?? repository.repositoryId;
			const choices = cloudProjectAutonomyChoices.includes(repository.autonomy) ? cloudProjectAutonomyChoices : [...cloudProjectAutonomyChoices, repository.autonomy];
			const select = this._content.add(new SelectBox(choices.map(choice => ({ text: autonomyLabel(choice) })), choices.indexOf(repository.autonomy), this.contextViewService, defaultSelectBoxStyles, {
				ariaLabel: localize('cloudProjects.settings.autonomy.label', "Autonomy for {0}", repository.fullName ?? repository.repositoryId),
			}));
			select.render(dom.append(row, dom.$('.select')));
			select.setEnabled(editable);
			this._content.add(select.onDidSelect(event => {
				if (choices[event.index] !== repository.autonomy) {
					void this._run(model.setRepositoryAutonomy(repository.repositoryId, choices[event.index]));
				}
			}));
		}
	}

	private _renderMemory(page: HTMLElement, model: CloudProjectSettingsModel, data: ICloudProjectSettingsData, editable: boolean): void {
		const section = this._section(page, localize('cloudProjects.settings.memory', "Project Memory"), localize('cloudProjects.settings.memory.description', "Notes the coordinator keeps for this project."));
		const baseline = data.memory.memory;
		const box = this._content.add(new InputBox(section, this.contextViewService, {
			ariaLabel: localize('cloudProjects.settings.memory.label', "Project memory"),
			flexibleHeight: true,
			flexibleMaxHeight: 320,
			inputBoxStyles: defaultInputBoxStyles,
		}));
		box.value = this._memoryDraft ?? baseline;
		const footer = dom.append(section, dom.$('.row'));
		const counter = dom.append(footer, dom.$('.muted'));
		const error = dom.append(section, dom.$('.error'));
		const save = this._button(footer, localize('cloudProjects.settings.memory.save', "Save Memory"), () => {
			const draft = box.value;
			return this._run(model.saveMemory(draft)).then(outcome => {
				// Whatever was typed stays unless the service now has it, so an unknown outcome never loses the text.
				if (outcome === 'succeeded') {
					this._memoryDraft = undefined;
					this._render();
				}
			});
		}, { enabled: false });
		const revert = this._button(footer, localize('cloudProjects.settings.memory.revert', "Revert"), () => {
			this._memoryDraft = undefined;
			this._render();
		}, { secondary: true, enabled: false });
		const update = () => {
			const draft = box.value;
			this._memoryDraft = draft === baseline ? undefined : draft;
			const message = model.validateMemory(draft);
			counter.textContent = localize('cloudProjects.settings.memory.count', "{0} of {1} characters", draft.length, CLOUD_PROJECT_MEMORY_MAX_LENGTH);
			error.textContent = message ?? '';
			const dirty = draft !== baseline;
			save.enabled = editable && dirty && !message;
			revert.enabled = !model.busy && dirty;
		};
		this._content.add(box.onDidChange(update));
		update();
		if (!editable) {
			box.disable();
		}
	}

	//#endregion

	//#region Account

	private _renderAccount(page: HTMLElement, model: CloudProjectsAccountSettingsModel): void {
		if (!model.writable) {
			this._notice(page, localize('cloudProjects.account.readOnly', "Your account can't change Cloud Projects. The settings are read-only."));
		}
		const state = model.state;
		if (state.kind !== 'ready') {
			this._renderState(page, state, () => this._reload(true));
			return;
		}
		const editable = model.writable && !model.busy;

		const defaults = this._section(page, localize('cloudProjects.account.defaults', "Defaults"), localize('cloudProjects.account.defaults.description', "Used for new work unless a project says otherwise."));
		this._renderDefault(defaults, localize('cloudProjects.account.model', "Model"), state.settings.defaultModelId, state.models?.map(entry => ({ id: entry.modelId, name: entry.name })), editable,
			id => this._run(model.update({ defaultModelId: id })));
		this._renderDefault(defaults, localize('cloudProjects.account.environment', "Environment"), state.settings.defaultEnvironmentId, state.environments?.map(entry => ({ id: entry.environmentId, name: entry.name })), editable,
			id => this._run(model.update({ defaultEnvironmentId: id })));

		const access = this._section(page, localize('cloudProjects.account.access', "Access"), '');
		if (!state.grant) {
			dom.append(access, dom.$('.muted')).textContent = localize('cloudProjects.account.grant.unavailable', "The access status couldn't be loaded.");
		} else {
			dom.append(access, dom.$('p')).textContent = state.grant.granted
				? localize('cloudProjects.account.grant.granted', "Access to your GitHub repositories is granted.")
				: localize('cloudProjects.account.grant.notGranted', "Access to your GitHub repositories is not granted.");
			if (state.grant.scopes.length) {
				dom.append(access, dom.$('.muted')).textContent = localize('cloudProjects.account.grant.scopes', "Scopes: {0}", state.grant.scopes.join(', '));
			}
		}

		const environments = this._section(page, localize('cloudProjects.account.environments', "Environments"), localize('cloudProjects.account.environments.description', "The environments available to your account."));
		if (!state.environments) {
			dom.append(environments, dom.$('.muted')).textContent = localize('cloudProjects.account.environments.unavailable', "The environments couldn't be loaded.");
		} else if (!state.environments.length) {
			dom.append(environments, dom.$('.muted')).textContent = localize('cloudProjects.account.environments.none', "No environments.");
		} else {
			const list = dom.append(environments, dom.$('ul'));
			for (const environment of state.environments) {
				dom.append(list, dom.$('li')).textContent = environment.name;
			}
		}
	}

	private _renderDefault(parent: HTMLElement, label: string, current: string | undefined, entries: readonly { readonly id: string; readonly name: string }[] | undefined, editable: boolean, change: (id: string) => Promise<unknown>): void {
		const row = dom.append(parent, dom.$('.row'));
		dom.append(row, dom.$('.name')).textContent = label;
		if (!entries) {
			dom.append(row, dom.$('.muted')).textContent = current ?? localize('cloudProjects.account.default.unavailable', "Unavailable");
			return;
		}
		const options = current !== undefined && !entries.some(entry => entry.id === current) ? [...entries, { id: current, name: current }] : entries;
		const select = this._content.add(new SelectBox(options.map(option => ({ text: option.name })), options.findIndex(option => option.id === current), this.contextViewService, defaultSelectBoxStyles, { ariaLabel: label }));
		select.render(dom.append(row, dom.$('.select')));
		select.setEnabled(editable && options.length > 0);
		this._content.add(select.onDidSelect(event => {
			if (options[event.index].id !== current) {
				void change(options[event.index].id);
			}
		}));
	}

	//#endregion

	private _renderState(page: HTMLElement, state: { readonly kind: 'loading' } | CloudProjectsSettingsFailure, retry: () => Promise<void>): void {
		const box = dom.append(page, dom.$('.state'));
		const text = dom.append(box, dom.$('p'));
		switch (state.kind) {
			case 'loading':
				text.textContent = localize('cloudProjects.settings.loading', "Loading settings…");
				return;
			case 'signedOut':
				text.textContent = localize('cloudProjects.settings.signedOut', "Sign in to GitHub in VS Code to use Cloud Projects.");
				break;
			case 'notAuthorized':
				text.textContent = localize('cloudProjects.settings.notAuthorized', "Your sign-in expired or your account isn't authorized for Cloud Projects.");
				break;
			case 'notFound':
				text.textContent = localize('cloudProjects.settings.notFound', "The project was deleted or you no longer have access to it.");
				break;
			case 'error':
				text.textContent = state.message;
				break;
		}
		this._button(box, localize('cloudProjects.settings.retry', "Retry"), retry, { secondary: true });
	}

	private async _run(operation: Promise<CloudProjectSettingsWriteOutcome>): Promise<CloudProjectSettingsWriteOutcome> {
		this._status = undefined;
		const outcome = await operation;
		this._status = describeOutcome(outcome);
		this._render();
		return outcome;
	}

	private _section(page: HTMLElement, title: string, description: string, kind?: string): HTMLElement {
		const section = dom.append(page, dom.$('.section'));
		if (kind) {
			section.classList.add(kind);
		}
		dom.append(section, dom.$('h2')).textContent = title;
		if (description) {
			dom.append(section, dom.$('p.muted')).textContent = description;
		}
		return section;
	}

	private _notice(parent: HTMLElement, text: string, warning = false): void {
		const notice = dom.append(parent, dom.$('.notice'));
		const icon: ThemeIcon = warning ? Codicon.warning : Codicon.info;
		dom.append(notice, dom.$(`span${ThemeIcon.asCSSSelector(icon)}`));
		dom.append(notice, dom.$('span')).textContent = text;
	}

	private _button(parent: HTMLElement, label: string, run: () => unknown, options: { readonly secondary?: boolean; readonly enabled?: boolean; readonly icon?: ThemeIcon } = {}): Button {
		const button = this._content.add(new Button(parent, { ...defaultButtonStyles, secondary: options.secondary }));
		button.label = label;
		if (options.icon) {
			button.icon = options.icon;
		}
		button.enabled = options.enabled ?? true;
		this._content.add(button.onDidClick(() => void run()));
		return button;
	}
}
