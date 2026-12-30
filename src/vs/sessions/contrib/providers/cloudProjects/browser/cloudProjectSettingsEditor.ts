/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectSettings.css';
import * as dom from '../../../../../base/browser/dom.js';
import { Button } from '../../../../../base/browser/ui/button/button.js';
import { Checkbox } from '../../../../../base/browser/ui/toggle/toggle.js';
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
import { defaultButtonStyles, defaultInputBoxStyles, defaultCheckboxStyles, defaultSelectBoxStyles } from '../../../../../platform/theme/browser/defaultStyles.js';
import { IThemeService } from '../../../../../platform/theme/common/themeService.js';
import { EditorPane } from '../../../../../workbench/browser/parts/editor/editorPane.js';
import { IEditorOpenContext } from '../../../../../workbench/common/editor.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { ICloudProjectSettingsData, CloudProjectSettingsModel, CloudProjectSettingsWriteOutcome, CloudProjectsAccountSettingsModel, CloudProjectsSettingsFailure, getCloudProjectsUtf8ByteLength, ICloudProjectsAccountChange } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsSettingsModel.js';
import { getCloudProjectAutonomyLabel, getCloudProjectAutonomyOptions, getCloudProjectFactoryAutonomyLabel, getCloudProjectFactoryAutonomyOptions, ICloudProjectAutonomyOption } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutonomy.js';
import { ICloudProjectsEnvironments } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsDataModels.js';
import { IEditorGroup } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { ICloudProjectsActionsService } from './cloudProjectsActionsService.js';
import { CloudProjectSettingsEditorInput } from './cloudProjectSettingsEditorInput.js';
import { createCloudProjectsWriteUi } from './cloudProjectsWriteUi.js';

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
	private _dailyWorkerCapDraft: string | undefined;
	private _needsYouCapDraft: string | undefined;
	private _enabledEnvironmentsDraft: ReadonlySet<string> | undefined;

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
		this._dailyWorkerCapDraft = this._needsYouCapDraft = this._enabledEnvironmentsDraft = undefined;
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

		if (project) {
			if (model.writable) {
				const appearance = this._section(page, localize('cloudProjects.settings.appearance', "Appearance"), localize('cloudProjects.settings.appearance.description', "The icon and color shown for the project."));
				this._button(appearance, localize('cloudProjects.settings.appearance.change', "Change Icon and Color…"), async () => {
					await this.actionsService.changeAppearance(project);
					this._render();
				}, { secondary: true, enabled: editable });
			}

			// A shared project can still be deleted by the person who can see it, so this stays available when the rest is read-only.
			const danger = this._section(page, localize('cloudProjects.settings.danger', "Danger Zone"), localize('cloudProjects.settings.danger.description', "Deleting the project also deletes its coordinator and sessions. This can't be undone."), 'danger');
			this._button(danger, localize('cloudProjects.settings.delete', "Delete Project…"), async () => {
				await this.actionsService.deleteProject(project);
				const index = this.cloudProjectsService.model.state;
				if (this.input && index.kind === 'ready' && !index.projects.some(candidate => candidate.projectId === project.projectId)) {
					await this.editorService.closeEditor({ editor: this.input, groupId: this.group.id });
				}
			}, { secondary: true, enabled: !busy });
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
		const input = this._content.add(new InputBox(row, this.contextViewService, { ariaLabel: localize('cloudProjects.settings.workerLimit.label', "Worker limit"), placeholder: localize('cloudProjects.settings.workerLimit.none', "No limit"), type: 'number', inputBoxStyles: defaultInputBoxStyles }));
		input.value = this._workerLimitDraft ?? (current !== undefined ? String(current) : '');
		const error = dom.$('.error');
		const save = this._button(row, localize('cloudProjects.settings.save', "Save"), () => {
			// An empty field removes the limit.
			const value = input.value.trim() === '' ? null : Number(input.value);
			return this._run(model.setWorkerLimit(value)).then(outcome => {
				if (outcome === 'succeeded') {
					this._workerLimitDraft = undefined;
				}
			});
		}, { enabled: false });
		const update = () => {
			const text = input.value.trim();
			const unchanged = text === (current !== undefined ? String(current) : '');
			this._workerLimitDraft = unchanged ? undefined : text;
			const message = text === '' ? undefined : model.validateWorkerLimit(Number(text));
			error.textContent = message ?? '';
			save.enabled = editable && !message && !unchanged;
		};
		this._content.add(input.onDidChange(update));
		section.appendChild(error);
		update();
		if (!editable) {
			input.disable();
		}
	}

	private _renderAutonomy(page: HTMLElement, model: CloudProjectSettingsModel, data: ICloudProjectSettingsData, editable: boolean): void {
		const section = this._section(page, localize('cloudProjects.settings.autonomy', "Autonomy"), localize('cloudProjects.settings.autonomy.description', "How much the coordinator may do without asking."));
		const { settings } = data;
		const notSet = localize('cloudProjects.settings.autonomy.notSet', "Not Set");
		this._renderLevelRow(section, localize('cloudProjects.settings.autonomy.project', "Project"), settings.autonomy, getCloudProjectAutonomyOptions(), getCloudProjectAutonomyLabel, notSet, editable,
			value => model.setProjectAutonomy({ autonomy: value, factoryAutonomy: settings.factoryAutonomy }));
		this._renderLevelRow(section, localize('cloudProjects.settings.autonomy.factory', "Changes to Its Own Setup"), settings.factoryAutonomy, getCloudProjectFactoryAutonomyOptions(), getCloudProjectFactoryAutonomyLabel, notSet, editable,
			value => model.setProjectAutonomy({ autonomy: settings.autonomy ?? null, factoryAutonomy: value }));

		// The per-repository levels are only offered when the service reports the repositories.
		if (!settings.repositories) {
			return;
		}
		if (!settings.repositories.length) {
			dom.append(section, dom.$('.muted')).textContent = localize('cloudProjects.settings.autonomy.none', "No repositories.");
			return;
		}
		for (const repository of settings.repositories) {
			this._renderLevelRow(section, repository.fullName ?? repository.repositoryId, repository.autonomy, getCloudProjectAutonomyOptions(), getCloudProjectAutonomyLabel,
				localize('cloudProjects.settings.autonomy.sameAsProject', "Same as Project"), editable,
				value => value === null ? Promise.resolve('invalid' as const) : model.setRepositoryAutonomy(repository.repositoryId, { autonomy: value }), true);
		}
	}

	/** One row with a select over the given levels. A value the service added later is kept as it is. */
	private _renderLevelRow(parent: HTMLElement, name: string, current: string | undefined, options: readonly ICloudProjectAutonomyOption[], labelOf: (value: string) => string, unsetLabel: string, editable: boolean, change: (value: string | null) => Promise<CloudProjectSettingsWriteOutcome>, unsetIsPlaceholder = false): void {
		const row = dom.append(parent, dom.$('.row'));
		dom.append(row, dom.$('.name')).textContent = name;
		const values: (string | null)[] = [null, ...options.map(option => option.value)];
		if (current !== undefined && !values.includes(current)) {
			values.push(current);
		}
		const select = this._content.add(new SelectBox(values.map(value => ({ text: value === null ? unsetLabel : labelOf(value), description: options.find(option => option.value === value)?.description })), values.indexOf(current ?? null), this.contextViewService, defaultSelectBoxStyles, {
			ariaLabel: localize('cloudProjects.settings.autonomy.label', "Autonomy for {0}", name),
		}));
		select.render(dom.append(row, dom.$('.select')));
		select.setEnabled(editable);
		this._content.add(select.onDidSelect(event => {
			const value = values[event.index];
			if (value !== (current ?? null) && !(unsetIsPlaceholder && value === null)) {
				void this._run(change(value));
			}
		}));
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
			return this._run(model.saveMemory(draft, () => this._confirmClearMemory())).then(outcome => {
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
			counter.textContent = localize('cloudProjects.settings.memory.count', "{0} of {1} bytes", getCloudProjectsUtf8ByteLength(draft), model.getMemoryMaxBytes());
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

		this._renderCaps(page, model, state.settings, editable);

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

		this._renderEnvironments(page, model, state.environments, editable);
	}

	private _renderCaps(page: HTMLElement, model: CloudProjectsAccountSettingsModel, settings: { readonly dailyWorkerCap?: number; readonly needsYouCap?: number }, editable: boolean): void {
		const section = this._section(page, localize('cloudProjects.account.limits', "Limits"), localize('cloudProjects.account.limits.description', "Caps that apply across all of your projects."));
		const row = (label: string, current: number | undefined, draft: string | undefined, onDraft: (value: string | undefined) => void) => {
			const line = dom.append(section, dom.$('.row'));
			dom.append(line, dom.$('.name')).textContent = label;
			const input = this._content.add(new InputBox(line, this.contextViewService, { ariaLabel: label, type: 'number', inputBoxStyles: defaultInputBoxStyles }));
			input.value = draft ?? (current !== undefined ? String(current) : '');
			if (!editable) {
				input.disable();
			}
			return input;
		};
		const daily = row(localize('cloudProjects.account.dailyWorkerCap', "Workers per day"), settings.dailyWorkerCap, this._dailyWorkerCapDraft, value => this._dailyWorkerCapDraft = value);
		const needsYou = row(localize('cloudProjects.account.needsYouCap', "Items waiting for you"), settings.needsYouCap, this._needsYouCapDraft, value => this._needsYouCapDraft = value);
		const footer = dom.append(section, dom.$('.row'));
		const error = dom.append(section, dom.$('.error'));
		const read = (): ICloudProjectsAccountChange => ({ dailyWorkerCap: Number(daily.value.trim() === '' ? NaN : daily.value), needsYouCap: Number(needsYou.value.trim() === '' ? NaN : needsYou.value) });
		const save = this._button(footer, localize('cloudProjects.account.save', "Save"), () => this._run(model.update(read())).then(outcome => {
			if (outcome === 'succeeded') {
				this._dailyWorkerCapDraft = this._needsYouCapDraft = undefined;
			}
		}), { enabled: false });
		const update = () => {
			this._dailyWorkerCapDraft = daily.value === String(settings.dailyWorkerCap) ? undefined : daily.value;
			this._needsYouCapDraft = needsYou.value === String(settings.needsYouCap) ? undefined : needsYou.value;
			const message = model.validate(read());
			const dirty = this._dailyWorkerCapDraft !== undefined || this._needsYouCapDraft !== undefined;
			error.textContent = dirty && message ? message : '';
			save.enabled = editable && dirty && !message;
		};
		this._content.add(daily.onDidChange(update));
		this._content.add(needsYou.onDidChange(update));
		update();
	}

	private _renderEnvironments(page: HTMLElement, model: CloudProjectsAccountSettingsModel, environments: ICloudProjectsEnvironments | undefined, editable: boolean): void {
		const section = this._section(page, localize('cloudProjects.account.environments', "Environments"), localize('cloudProjects.account.environments.description', "The environments your projects may use."));
		if (!environments) {
			dom.append(section, dom.$('.muted')).textContent = localize('cloudProjects.account.environments.unavailable', "The environments couldn't be loaded.");
			return;
		}
		if (!environments.environments.length) {
			dom.append(section, dom.$('.muted')).textContent = localize('cloudProjects.account.environments.none', "No environments.");
			return;
		}
		const enabled = new Set(this._enabledEnvironmentsDraft ?? environments.environments.filter(environment => environment.enabled).map(environment => environment.environmentId));
		const list = dom.append(section, dom.$('ul'));
		for (const environment of environments.environments) {
			const item = dom.append(list, dom.$('li'));
			const box = this._content.add(new Checkbox(environment.name, enabled.has(environment.environmentId), defaultCheckboxStyles));
			item.appendChild(box.domNode);
			dom.append(item, dom.$('span')).textContent = environment.name;
			if (!editable) {
				box.disable();
			}
			this._content.add(box.onChange(() => {
				if (box.checked) {
					enabled.add(environment.environmentId);
				} else {
					enabled.delete(environment.environmentId);
				}
				this._enabledEnvironmentsDraft = enabled;
				const message = model.validateEnabledEnvironments([...enabled]);
				error.textContent = message ?? '';
				save.enabled = editable && !message;
			}));
		}
		const footer = dom.append(section, dom.$('.row'));
		const error = dom.append(section, dom.$('.error'));
		const save = this._button(footer, localize('cloudProjects.account.environments.save', "Save Environments"), () => this._run(model.setEnabledEnvironments([...enabled])).then(outcome => {
			if (outcome === 'succeeded') {
				this._enabledEnvironmentsDraft = undefined;
			}
		}), { enabled: false });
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

	private async _confirmClearMemory(): Promise<boolean> {
		const { confirmed } = await this.dialogService.confirm({
			type: 'warning',
			message: localize('cloudProjects.settings.memory.clear.message', "Clear the project memory?"),
			detail: localize('cloudProjects.settings.memory.clear.detail', "The coordinator will no longer have these notes."),
			primaryButton: localize({ key: 'cloudProjects.settings.memory.clear.confirm', comment: ['&& denotes a mnemonic'] }, "&&Clear"),
		});
		return confirmed;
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
