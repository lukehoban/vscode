/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjectSettings.css';
import * as dom from '../../../../../base/browser/dom.js';
import { findCloudProjectElements } from './cloudProjectViewUtils.js';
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
import { IOpenerService } from '../../../../../platform/opener/common/opener.js';
import { IEditorOptions } from '../../../../../platform/editor/common/editor.js';
import { IInstantiationService } from '../../../../../platform/instantiation/common/instantiation.js';
import { INotificationService } from '../../../../../platform/notification/common/notification.js';
import { IStorageService } from '../../../../../platform/storage/common/storage.js';
import { ITelemetryService } from '../../../../../platform/telemetry/common/telemetry.js';
import { defaultButtonStyles, defaultInputBoxStyles, defaultCheckboxStyles, defaultSelectBoxStyles } from '../../../../../platform/theme/browser/defaultStyles.js';
import { IThemeService } from '../../../../../platform/theme/common/themeService.js';
import { EditorPane } from '../../../../../workbench/browser/parts/editor/editorPane.js';
import { IEditorOpenContext } from '../../../../../workbench/common/editor.js';
import { CloudProjectConnectorsModel, CloudProjectSystemAgentsModel } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAgentsConnectors.js';
import { ICloudProjectsDraftsService } from './cloudProjectsDraftsService.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { getCloudProjectSettingsSignature, canEditCloudProjectRepositories, canRemoveCloudProjectRepository, CLOUD_PROJECT_MAX_REPOSITORIES } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsRepositoryRules.js';
import { captureFocus, restoreFocus } from './cloudProjectInboxWorkersUtils.js';
import { ICloudProjectSettingsData, CloudProjectSettingsModel, CloudProjectSettingsWriteOutcome, CloudProjectsAccountSettingsModel, CloudProjectsSettingsFailure, getCloudProjectsUtf8ByteLength, ICloudProjectsAccountChange, isShownCloudProjectsEnvironmentKind } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsSettingsModel.js';
import { getCloudProjectAutonomyLabel, describeCustomCloudProjectAutonomy, getCloudProjectAutonomyOptions, getCloudProjectFactoryAutonomyDescription, getCloudProjectFactoryAutonomyLabel, getCloudProjectFactoryAutonomyOptions, getCloudProjectResponsibilities, isCloudProjectAutonomyAllowedFor, isCustomCloudProjectAutonomy, ICloudProjectAutonomyOption } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutonomy.js';
import { ICloudProjectMemory, ICloudProjectsEnvironments, ICloudProjectsAccountSettings } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsDataModels.js';
import { IEditorGroup } from '../../../../../workbench/services/editor/common/editorGroupsService.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { ICloudProjectsActionsService } from './cloudProjectsActionsService.js';
import { CloudProjectChatNotice } from './cloudProjectChatNotice.js';
import { CloudProjectSettingsEditorInput } from './cloudProjectSettingsEditorInput.js';
import { createCloudProjectsWriteUi } from './cloudProjectsWriteUi.js';

/** The line shown after a change, or `undefined` when the notification already says everything. */
function describeOutcome(outcome: CloudProjectSettingsWriteOutcome): string | undefined {
	switch (outcome) {
		case 'succeeded': return localize('cloudProjects.settings.saved', "Saved.");
		case 'conflict': return localize('cloudProjects.settings.conflict', "Changed elsewhere. Showing the latest; try again.");
		case 'unknown': return localize('cloudProjects.settings.unknown', "Cloud Projects couldn't confirm the change. Try again to check.");
		case 'failed':
		case 'gone': return localize('cloudProjects.settings.notSaved', "Not saved.");
		default: return undefined;
	}
}

/** Names an environment status. Statuses the service adds later read as unknown. */
function describeEnvironmentStatus(status: string): string {
	switch (status) {
		case 'online': return localize('cloudProjects.environment.online', "Online");
		case 'offline': return localize('cloudProjects.environment.offline', "Offline");
		case 'waking': return localize('cloudProjects.environment.waking', "Waking");
		case 'degraded': return localize('cloudProjects.environment.degraded', "Degraded");
		case 'draining': return localize('cloudProjects.environment.draining', "Draining");
		case 'failed': return localize('cloudProjects.environment.failed', "Failed");
		case 'missing': return localize('cloudProjects.environment.missing', "Missing");
		default: return localize('cloudProjects.environment.unknown', "Unknown");
	}
}

/** Presents the settings of one project, or the account-level settings, from their models. */
export class CloudProjectSettingsEditor extends EditorPane {

	static readonly ID = 'sessions.editor.cloudProjectSettings';

	private _host: HTMLElement | undefined;
	private _chatNotice: CloudProjectChatNotice | undefined;
	private _root: HTMLElement | undefined;
	private readonly _inputStore = this._register(new DisposableStore());
	private readonly _content = this._register(new DisposableStore());
	private _projectModel: CloudProjectSettingsModel | undefined;
	private _accountModel: CloudProjectsAccountSettingsModel | undefined;
	private _shared = false;
	private _status: string | undefined;
	private _memoryDraft: string | undefined;
	private _workerLimitDraft: string | undefined;
	private _agentsModel: CloudProjectSystemAgentsModel | undefined;
	private _connectorsModel: CloudProjectConnectorsModel | undefined;
	private readonly _agentDrafts = new Map<string, string>();
	private _renderedSignature: string | undefined;
	private _workerLimitBase: number | undefined;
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
		@IOpenerService private readonly openerService: IOpenerService,
		@IEditorService private readonly editorService: IEditorService,
		@ICloudProjectsService private readonly cloudProjectsService: ICloudProjectsService,
		@ICloudProjectsActionsService private readonly actionsService: ICloudProjectsActionsService,
		@IInstantiationService private readonly instantiationService: IInstantiationService,
		@ICloudProjectsDraftsService private readonly draftsService: ICloudProjectsDraftsService,
	) {
		super(CloudProjectSettingsEditor.ID, group, telemetryService, themeService, storageService);
	}

	protected override createEditor(parent: HTMLElement): void {
		this._host = dom.append(parent, dom.$('.cloud-project-settings-host'));
		this._chatNotice = this._register(this.instantiationService.createInstance(CloudProjectChatNotice, this._host, () => this.focus()));
		this._root = dom.append(this._host, dom.$('.cloud-project-settings'));
		this._root.tabIndex = -1;
		this._root.setAttribute('role', 'region');
	}

	override focus(): void {
		super.focus();
		// The root outlives every re-render, unlike the controls, so focus isn't lost when the settings finish loading.
		if (this._root && !dom.isAncestorOfActiveElement(this._root)) {
			this._root.focus();
		}
	}

	override async setInput(input: CloudProjectSettingsEditorInput, options: IEditorOptions | undefined, context: IEditorOpenContext, token: CancellationToken): Promise<void> {
		await super.setInput(input, options, context, token);
		if (token.isCancellationRequested) {
			return;
		}
		this._chatNotice?.setPage(input.target.kind === 'project' ? { input, project: input.target.project } : undefined);
		this._inputStore.clear();
		this._status = undefined;
		this._memoryDraft = undefined;
		this._workerLimitDraft = undefined;
		this._workerLimitBase = undefined;
		this._dailyWorkerCapDraft = this._needsYouCapDraft = this._enabledEnvironmentsDraft = undefined;
		this._projectModel = this._accountModel = this._agentsModel = this._connectorsModel = undefined;
		this._agentDrafts.clear();

		const data = this.cloudProjectsService.data;
		const ui = createCloudProjectsWriteUi(this.dialogService, this.notificationService);
		const target = input.target;
		const writable = this.cloudProjectsService.model.writable;
		if (target.kind === 'project') {
			this._shared = target.shared;
			const model = this._projectModel = this._inputStore.add(new CloudProjectSettingsModel({ projectId: target.project.projectId, writable: writable && !target.shared, coordinatorSessionId: target.project.coordinator?.sessionId }, data, ui));
			this._inputStore.add(model.onDidChange(() => this._render()));
			const agents = this._agentsModel = this._inputStore.add(new CloudProjectSystemAgentsModel(target.project.projectId, writable && !target.shared, data, ui));
			this._inputStore.add(agents.onDidChange(() => this._render()));
		} else {
			const model = this._accountModel = this._inputStore.add(new CloudProjectsAccountSettingsModel(writable, data, ui));
			this._inputStore.add(model.onDidChange(() => this._render()));
			const connectors = this._connectorsModel = this._inputStore.add(new CloudProjectConnectorsModel(data, ui, writable));
			this._inputStore.add(connectors.onDidChange(() => this._render()));
		}
		this._inputStore.add(this.cloudProjectsService.model.onDidChange(() => {
			// The project index refreshes on its own; nothing is rebuilt, so nothing typed or focused is lost, unless what is shown changed.
			if (getCloudProjectSettingsSignature(this._currentProject(), this.cloudProjectsService.model.writable) !== this._renderedSignature) {
				this._render();
			}
		}));
		this._render();
		void this._reload(true);
	}

	/** The unsaved text kept for the project while this editor was closed, if the saved text it was typed over is unchanged. */
	private _restoreText(projectId: string | undefined, item: string, baseline: string): string | undefined {
		const draft = projectId ? this.draftsService.get<string>(projectId, 'settings', item) : undefined;
		return draft && draft.version === baseline ? draft.value : undefined;
	}

	/** Keeps or drops the unsaved text so it survives this editor being closed. Only free text for projects is kept, never secrets. */
	private _keepText(projectId: string | undefined, item: string, baseline: string, text: string | undefined): void {
		if (!projectId) {
			return;
		}
		if (text === undefined) {
			this.draftsService.delete(projectId, 'settings', item);
		} else {
			this.draftsService.set(projectId, 'settings', item, { version: baseline, value: text });
		}
	}

	private _projectId(): string | undefined {
		const target = this.input instanceof CloudProjectSettingsEditorInput ? this.input.target : undefined;
		return target?.kind === 'project' && !target.shared ? target.project.projectId : undefined;
	}

	override clearInput(): void {
		this._chatNotice?.setPage(undefined);
		this._inputStore.clear();
		this._content.clear();
		this._projectModel = this._accountModel = this._agentsModel = this._connectorsModel = undefined;
		super.clearInput();
	}

	override layout(dimension: dom.Dimension): void {
		if (this._host) {
			this._host.style.height = `${dimension.height}px`;
		}
	}

	private _reload(showLoading: boolean): Promise<void> {
		return Promise.all([(this._projectModel ?? this._accountModel)?.load({ showLoading }), (this._agentsModel ?? this._connectorsModel)?.load({ showLoading })]).then(() => undefined);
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
		// A re-render replaces the controls, so focus and the caret are put back on the one that had them.
		const focus = captureFocus(this._root);
		this._content.clear();
		dom.clearNode(this._root);
		const page = dom.append(this._root, dom.$('.cloud-project-settings-page'));

		const header = dom.append(page, dom.$('.header'));
		const title = dom.append(header, dom.$('h1'));
		const project = this._currentProject();
		title.textContent = project
			? localize('cloudProjects.settings.shortTitle', "Settings")
			: localize('cloudProjects.settings.accountShortTitle', "Account Settings");
		dom.append(header, dom.$('.project', undefined, project?.name ?? localize('cloudProjects.settings.allProjects', "Cloud Projects")));
		this._root.setAttribute('aria-label', project
			? localize('cloudProjects.settings.projectTitle', "{0} Settings", project.name)
			: localize('cloudProjects.settings.accountTitle', "Cloud Projects Account Settings"));
		const refresh = this._button(header, localize('cloudProjects.settings.refresh', "Refresh"), async () => {
			await Promise.all([this._reload(false), this.cloudProjectsService.model.refresh()]);
			this._status = localize('cloudProjects.settings.refreshed', "Settings refreshed.");
			this._render();
		}, { secondary: true });
		refresh.enabled = !(this._projectModel?.busy || this._accountModel?.busy);

		const status = dom.append(page, dom.$('.status'));
		status.setAttribute('role', 'status');
		status.textContent = this._status ?? '';

		if (this._projectModel) {
			this._renderProject(page, this._projectModel, project);
		} else if (this._accountModel) {
			this._renderAccount(page, this._accountModel);
		}
		this._renderedSignature = getCloudProjectSettingsSignature(project, this.cloudProjectsService.model.writable);
		for (const tag of ['button', 'input', 'textarea', 'select']) {
			for (const [index, control] of findCloudProjectElements(this._root, element => element.tagName.toLowerCase() === tag).entries()) {
				(control as HTMLElement).dataset.focusKey = `${tag}:${control.getAttribute('aria-label') ?? control.textContent ?? ''}#${index}`;
			}
		}
		restoreFocus(this._root, focus);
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
		if (model.readOnlyReason) {
			this._notice(page, model.readOnlyReason, true);
		}
		const { data } = state;
		const busy = model.busy;
		const editable = model.writable && !busy && !model.readOnlyReason;

		if (project) {
			this._renderRepositories(page, project, model.writable && !busy);
		}
		this._renderStop(page, model, data, editable);
		if (data.workerLimitReadFailed) {
			this._renderReadFailure(page, localize('cloudProjects.settings.workerLimit', "Sessions at Once"), localize('cloudProjects.settings.workerLimit.loadFailed', "Couldn't load the session limit."));
		} else {
			this._renderWorkerLimit(page, model, data, editable);
		}
		this._renderAutonomy(page, model, data, editable, project);
		if (this._agentsModel) {
			this._renderAgents(page, this._agentsModel);
		}
		const connectors = this._section(page, localize('cloudProjects.settings.connectors', "Connectors"), localize('cloudProjects.settings.connectors.description', "Services your projects can use are connected in your account settings, not per project."));
		this._button(connectors, localize('cloudProjects.settings.connectors.open', "Open Account Settings to Manage Connectors"), () => this.editorService.openEditor(new CloudProjectSettingsEditorInput({ kind: 'account' }), { pinned: true }), { secondary: true });
		if (data.memoryReadFailed) {
			this._renderReadFailure(page, localize('cloudProjects.settings.memory', "Project Memory"), localize('cloudProjects.settings.memory.loadFailed', "Couldn't load the memory."));
		} else if (data.memory) {
			this._renderMemory(page, model, data, data.memory, editable);
		}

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

	private _renderRepositories(page: HTMLElement, project: ICloudProject, editable: boolean): void {
		const repositories = project.repositories.repositories;
		const section = this._section(page, localize('cloudProjects.settings.repositories', "Repositories"), localize('cloudProjects.settings.repositories.description', "The repositories the project's sessions work in."));
		const list = dom.append(section, dom.$('ul'));
		list.setAttribute('aria-label', localize('cloudProjects.settings.repositories.list', "Repositories of the project"));
		const canEdit = editable && canEditCloudProjectRepositories(project, true);
		const onlyOne = !canRemoveCloudProjectRepository(repositories.length);
		for (const repository of repositories) {
			const item = dom.append(list, dom.$('li.row'));
			dom.append(item, dom.$('span.name')).textContent = repository.fullName;
			if (onlyOne) {
				dom.append(item, dom.$('span.muted')).textContent = localize('cloudProjects.settings.repositories.kept', "Only repository, kept");
			} else if (canEdit) {
				const remove = this._button(item, localize('cloudProjects.settings.repositories.remove', "Remove"), async () => {
					await this.actionsService.removeRepository(project, repository);
					this._render();
				}, { secondary: true });
				remove.element.setAttribute('aria-label', localize('cloudProjects.settings.repositories.removeNamed', "Remove {0}", repository.fullName));
			}
		}
		if (editable && !canEdit) {
			dom.append(section, dom.$('p.muted')).textContent = localize('cloudProjects.settings.repositories.notEditable', "The repositories of this project can't be changed here.");
		}
		const atLimit = repositories.length >= CLOUD_PROJECT_MAX_REPOSITORIES;
		if (canEdit) {
			const add = this._button(section, localize('cloudProjects.settings.repositories.add', "Add Repositories…"), async () => {
				await this.actionsService.addRepositories(project);
				this._render();
			}, { secondary: true, enabled: !atLimit });
			add.element.setAttribute('aria-label', localize('cloudProjects.settings.repositories.addLabel', "Add repositories to the project"));
		}
		if (atLimit) {
			dom.append(section, dom.$('p.muted')).textContent = localize('cloudProjects.settings.repositories.limit', "A project can have at most {0} repositories.", CLOUD_PROJECT_MAX_REPOSITORIES);
		}
		dom.append(section, dom.$('p.muted')).textContent = localize('cloudProjects.settings.repositories.note', "Removing a repository doesn't stop sessions already running in it.");
	}

	private _renderStop(page: HTMLElement, model: CloudProjectSettingsModel, data: ICloudProjectSettingsData, editable: boolean): void {
		const section = this._section(page, localize('cloudProjects.settings.stop', "Stop and Resume"), data.stopped
			? localize('cloudProjects.settings.stopped', "The project is stopped. New commands are held and automations are paused.")
			: localize('cloudProjects.settings.running', "The project is running. Stopping it stops its running sessions and holds new ones."));
		if (data.stopUnchecked) {
			this._notice(section, localize('cloudProjects.settings.stopUnchecked', "Some sessions could not be checked and may still be running."), true);
		}
		if (data.stopIncomplete) {
			this._notice(section, localize('cloudProjects.settings.stopIncomplete', "The last stop did not finish. Stop again to send the same request once more."), true);
		}
		if (data.stopped) {
			this._button(section, localize('cloudProjects.settings.resume', "Resume Project"), () => this._run(model.resume()), { enabled: editable });
		} else {
			this._button(section, data.stopIncomplete ? localize('cloudProjects.settings.stopAgain', "Stop Again") : localize('cloudProjects.settings.stopButton', "Stop Project"), async () => {
				// Stopping again after an incomplete stop resends the same request, so it needs no new confirmation.
				if (data.stopIncomplete || await this._confirmStop()) {
					await this._run(model.stop());
				}
			}, { secondary: true, enabled: editable });
		}
	}

	private _renderReadFailure(page: HTMLElement, title: string, message: string): void {
		const section = this._section(page, title, message);
		this._notice(section, message, true);
		this._button(section, localize('cloudProjects.settings.reload', "Reload"), () => void this._reload(false));
	}

	private _renderWorkerLimit(page: HTMLElement, model: CloudProjectSettingsModel, data: ICloudProjectSettingsData, editable: boolean): void {
		const max = data.workerLimit.maxWorkerLimit;
		const section = this._section(page, localize('cloudProjects.settings.workerLimit', "Sessions at Once"), max !== undefined
			? localize('cloudProjects.settings.workerLimit.descriptionMax', "How many sessions can run at once, up to {0}.", max)
			: localize('cloudProjects.settings.workerLimit.description', "How many sessions can run at once."));
		const running = data.running;
		const current = data.workerLimit.workerLimit;
		if (running?.running !== undefined) {
			const limit = current ?? data.workerLimit.effectiveLimit ?? running.limit;
			dom.append(section, dom.$('p.muted')).textContent = running.partial
				? localize('cloudProjects.settings.running.partial', "At least {0} running", running.running)
				: limit !== undefined
					? localize('cloudProjects.settings.running.ofLimit', "{0} running of {1}", running.running, limit)
					: localize('cloudProjects.settings.running.count', "{0} running", running.running);
		}
		const row = dom.append(section, dom.$('.row'));
		const input = this._content.add(new InputBox(row, this.contextViewService, { ariaLabel: localize('cloudProjects.settings.workerLimit.label', "Sessions at once"), placeholder: localize('cloudProjects.settings.workerLimit.none', "No limit"), type: 'number', inputBoxStyles: defaultInputBoxStyles }));
		input.value = this._workerLimitDraft ?? (current !== undefined ? String(current) : '');
		const error = dom.$('.error');
		error.setAttribute('role', 'alert');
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
			if (this._workerLimitDraft === undefined && !unchanged) {
				this._workerLimitBase = current;
			}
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
		if (this._workerLimitDraft !== undefined && this._workerLimitBase !== current) {
			// The limit changed elsewhere while it was being edited. The typed text stays until the person asks for the current value.
			this._notice(section, localize('cloudProjects.settings.workerLimit.changed', "The session limit changed elsewhere. Your edit is kept."), true);
			this._button(section, localize('cloudProjects.settings.workerLimit.load', "Load Current Session Limit"), () => {
				this._workerLimitDraft = undefined;
				this._render();
			}, { secondary: true });
		}
		dom.append(section, dom.$('p.muted')).textContent = localize('cloudProjects.settings.workerLimit.footer', "Changes apply when new sessions start. Running sessions continue.");
	}

	private _renderAutonomy(page: HTMLElement, model: CloudProjectSettingsModel, data: ICloudProjectSettingsData, editable: boolean, project: ICloudProject | undefined): void {
		const section = this._section(page, localize('cloudProjects.settings.autonomy', "Autonomy"), localize('cloudProjects.settings.autonomy.description', "How much sessions may do without asking you."));
		const { settings } = data;
		const level = settings.autonomy ?? settings.effectiveAutonomy;
		const factory = settings.factoryAutonomy ?? settings.effectiveFactoryAutonomy;
		const reportsFactory = settings.effectiveFactoryAutonomy !== undefined;
		const custom = isCustomCloudProjectAutonomy(level, factory);
		const notSet = localize('cloudProjects.settings.autonomy.notSet', "Not Set");
		const options = getCloudProjectAutonomyOptions();
		const labelOf = custom && level !== undefined && factory !== undefined ? () => describeCustomCloudProjectAutonomy(level, factory) : getCloudProjectAutonomyLabel;
		this._renderLevelRow(section, localize('cloudProjects.settings.autonomy.project', "Project"), level, custom ? [] : options, level === undefined ? notSet : undefined, labelOf, editable,
			value => value === null ? Promise.resolve('invalid' as const) : model.setLevel(value));
		if (reportsFactory) {
			const factoryOptions = getCloudProjectFactoryAutonomyOptions();
			this._renderLevelRow(section, localize('cloudProjects.settings.autonomy.factory', "Change Automations"), factory, factoryOptions, factory === undefined ? notSet : undefined, getCloudProjectFactoryAutonomyLabel, editable,
				value => value === null ? Promise.resolve('invalid' as const) : model.setFactoryLevel(value));
			const description = factory ? getCloudProjectFactoryAutonomyDescription(factory) : undefined;
			if (description) {
				dom.append(section, dom.$('p.muted')).textContent = description;
			}
		}
		const rows = getCloudProjectResponsibilities(level, factory, !reportsFactory);
		if (rows.length) {
			const list = dom.append(section, dom.$('ul.responsibilities'));
			for (const row of rows) {
				const item = dom.append(list, dom.$('li'));
				dom.append(item, dom.$('span.name')).textContent = row.label;
				dom.append(item, dom.$('span.value')).textContent = row.value;
			}
		}
		dom.append(section, dom.$('p.muted')).textContent = localize('cloudProjects.settings.autonomy.footer', "Applies to the project's agent and every repository without its own level. Repositories can use a lower level, never a higher one.");

		// The per-repository levels are only offered when the service reports the repositories.
		if (!settings.repositories) {
			return;
		}
		if (!settings.repositories.length) {
			dom.append(section, dom.$('.muted')).textContent = localize('cloudProjects.settings.autonomy.none', "No repositories.");
			return;
		}
		const projectLevel = settings.effectiveAutonomy ?? settings.autonomy;
		const usesProject = localize('cloudProjects.settings.autonomy.usesProject', "Uses Project Level");
		const lower = (candidates: readonly ICloudProjectAutonomyOption[]) => candidates.filter(option => isCloudProjectAutonomyAllowedFor(option.value, projectLevel));
		for (const repository of settings.repositories) {
			// The settings only carry ids, so the name comes from the project's own repository list.
			const name = repository.fullName ?? project?.repositories.repositories.find(candidate => candidate.repositoryId === repository.repositoryId)?.fullName ?? repository.repositoryId;
			this._renderLevelRow(section, localize('cloudProjects.settings.autonomy.repository', "{0}: Level", name), repository.autonomy, lower(options), usesProject, getCloudProjectAutonomyLabel, editable,
				value => model.setRepositoryAutonomy(repository.repositoryId, { autonomy: value }), repository.autonomy !== undefined && !isCloudProjectAutonomyAllowedFor(repository.autonomy, projectLevel));
			if (reportsFactory) {
				this._renderLevelRow(section, localize('cloudProjects.settings.autonomy.repositoryFactory', "{0}: Change Automations", name), repository.factoryAutonomy, getCloudProjectFactoryAutonomyOptions(), usesProject, getCloudProjectFactoryAutonomyLabel, editable,
					value => model.setRepositoryAutonomy(repository.repositoryId, { factoryAutonomy: value }));
			}
		}
	}

	/**
	 * One row with a select over the given levels. A first entry means no value of its own and clears one. A value the service
	 * added later is kept as it is, and one above the level of the project is shown as capped.
	 */
	private _renderLevelRow(parent: HTMLElement, name: string, current: string | undefined, options: readonly ICloudProjectAutonomyOption[], unsetLabel: string | undefined, labelOf: (value: string) => string, editable: boolean, change: (value: string | null) => Promise<CloudProjectSettingsWriteOutcome>, capped = false): void {
		const row = dom.append(parent, dom.$('.row'));
		dom.append(row, dom.$('.name')).textContent = name;
		const values: (string | null)[] = [...(unsetLabel !== undefined ? [null] : []), ...options.map(option => option.value)];
		if (current !== undefined && !values.includes(current)) {
			values.push(current);
		}
		const texts = values.map(value => value === null ? unsetLabel! : value === current && capped
			? localize('cloudProjects.settings.autonomy.capped', "{0} (Capped by the Project)", labelOf(value))
			: labelOf(value));
		const select = this._content.add(new SelectBox(texts.map(text => ({ text })), Math.max(0, values.indexOf(current ?? null)), this.contextViewService, defaultSelectBoxStyles, {
			ariaLabel: localize('cloudProjects.settings.autonomy.label', "Autonomy for {0}", name),
		}));
		const selectContainer = dom.append(row, dom.$('.select'));
		select.render(selectContainer);
		// Long option text is cut off by the dropdown arrow, so the full text is also the tooltip.
		selectContainer.title = texts[Math.max(0, values.indexOf(current ?? null))];
		select.setEnabled(editable);
		this._content.add(select.onDidSelect(event => {
			const value = values[event.index];
			if (value !== (current ?? null)) {
				void this._run(change(value));
			}
		}));
	}

	private _renderMemory(page: HTMLElement, model: CloudProjectSettingsModel, data: ICloudProjectSettingsData, memory: ICloudProjectMemory, editable: boolean): void {
		const section = this._section(page, localize('cloudProjects.settings.memory', "Project Memory"), localize('cloudProjects.settings.memory.description', "Notes the coordinator keeps for this project."));
		const baseline = memory.memory;
		if (memory.updatedBy) {
			dom.append(section, dom.$('p.muted')).textContent = memory.updatedBy === 'owner'
				? localize('cloudProjects.settings.memory.updatedByYou', "Last updated by you.")
				: memory.updatedBy === 'coordinator'
					? localize('cloudProjects.settings.memory.updatedByAgent', "Last updated by the project's agent.")
					: localize('cloudProjects.settings.memory.updatedByOther', "Last updated by someone else.");
		}
		dom.append(section, dom.$('p.muted')).textContent = localize('cloudProjects.settings.memory.warning', "Saving replaces all of it. Don't store secrets here.");
		const box = this._content.add(new InputBox(section, this.contextViewService, {
			ariaLabel: localize('cloudProjects.settings.memory.label', "Project memory"),
			flexibleHeight: true,
			flexibleMaxHeight: 320,
			inputBoxStyles: defaultInputBoxStyles,
		}));
		const projectId = this._projectId();
		this._memoryDraft ??= this._restoreText(projectId, 'memory', baseline);
		box.value = this._memoryDraft ?? baseline;
		const footer = dom.append(section, dom.$('.row'));
		const counter = dom.append(footer, dom.$('.muted'));
		const error = dom.append(section, dom.$('.error'));
		const save = this._button(footer, localize('cloudProjects.settings.memory.save', "Save Memory"), () => {
			const draft = box.value;
			return this._run(model.saveMemory(draft, () => this._confirmClearMemory())).then(outcome => {
				// Whatever was typed stays unless the service now has it, so an unknown outcome never loses the text.
				if (outcome === 'succeeded') {
					this._keepText(projectId, 'memory', baseline, undefined);
					if (this._projectId() === projectId) {
						this._memoryDraft = undefined;
						this._render();
					}
				}
			});
		}, { enabled: false });
		const revert = this._button(footer, localize('cloudProjects.settings.memory.revert', "Revert"), () => {
			this._memoryDraft = undefined;
			this._keepText(projectId, 'memory', baseline, undefined);
			this._render();
		}, { secondary: true, enabled: false });
		const update = () => {
			const draft = box.value;
			this._memoryDraft = draft === baseline ? undefined : draft;
			this._keepText(projectId, 'memory', baseline, this._memoryDraft);
			const message = model.validateMemory(draft);
			counter.textContent = localize('cloudProjects.settings.memory.count', "{0} of {1} bytes", getCloudProjectsUtf8ByteLength(draft).toLocaleString(), model.getMemoryMaxBytes().toLocaleString());
			error.setAttribute('role', 'alert');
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

	//#region Built-in agents and connectors

	private _renderAgents(page: HTMLElement, model: CloudProjectSystemAgentsModel): void {
		const section = this._section(page, localize('cloudProjects.settings.agents', "Built-in Agents"), localize('cloudProjects.settings.agents.description', "Agents that work for this project. Each one can be turned off or given its own instructions."));
		const state = model.state;
		if (state.kind !== 'ready') {
			this._renderState(section, state, () => model.load({ showLoading: true }));
			return;
		}
		if (model.blocked) {
			this._notice(section, model.blockedMessage ?? '', true);
		}
		if (!state.data.agents.length) {
			dom.append(section, dom.$('p.muted')).textContent = localize('cloudProjects.settings.agents.none', "No built-in agents are available.");
		}
		const editable = model.editable && !model.busy;
		const projectId = this._projectId();
		for (const agent of state.data.agents) {
			const agentName = agent.name ?? agent.role;
			const card = dom.append(section, dom.$('.section'));
			card.setAttribute('role', 'group');
			card.setAttribute('aria-label', agentName);
			dom.append(card, dom.$('h3')).textContent = agentName;
			if (agent.description) {
				dom.append(card, dom.$('p.muted')).textContent = agent.description;
			}
			const toggleRow = dom.append(card, dom.$('.row.toggle'));
			if (agent.enabled === undefined) {
				// An unreported state is not shown as an unticked box, which would claim it is off.
				dom.append(toggleRow, dom.$('span.muted')).textContent = localize('cloudProjects.settings.agents.onUnknown', "Whether this is turned on isn't reported.");
			}
			const toggle = this._content.add(new Checkbox(localize('cloudProjects.settings.agents.on', "Turned on"), agent.enabled ?? false, defaultCheckboxStyles));
			toggle.domNode.setAttribute('aria-label', localize('cloudProjects.settings.agents.onFor', "{0} is on", agentName));
			if (agent.enabled !== undefined) {
				toggleRow.appendChild(toggle.domNode);
				dom.append(toggleRow, dom.$('span')).textContent = localize('cloudProjects.settings.agents.onLabel', "Turned on");
			}
			if (agent.enabled === undefined || !editable) {
				toggle.disable();
			}
			this._content.add(toggle.onChange(() => void this._runAgent(model.setEnabled(agent.role, toggle.checked))));
			const baseline = agent.prompt ?? '';
			const box = this._content.add(new InputBox(card, this.contextViewService, {
				ariaLabel: localize('cloudProjects.settings.agents.instructions', "Instructions for {0}", agentName),
				flexibleHeight: true,
				flexibleMaxHeight: 240,
				inputBoxStyles: defaultInputBoxStyles,
			}));
			const restored = this._agentDrafts.has(agent.role) ? undefined : this._restoreText(projectId, `agent:${agent.role}`, baseline);
			if (restored !== undefined) {
				this._agentDrafts.set(agent.role, restored);
			}
			box.value = this._agentDrafts.get(agent.role) ?? baseline;
			const footer = dom.append(card, dom.$('.row'));
			const counter = dom.append(footer, dom.$('.muted'));
			const error = dom.append(card, dom.$('.error'));
			const save = this._button(footer, localize('cloudProjects.settings.agents.save', "Save Instructions"), async () => {
				const outcome = await this._runAgent(model.savePrompt(agent.role, box.value));
				if (outcome === 'succeeded') {
					this._keepText(projectId, `agent:${agent.role}`, baseline, undefined);
					if (this._projectId() === projectId) {
						this._agentDrafts.delete(agent.role);
						this._render();
					}
				}
			}, { enabled: false });
			this._button(footer, localize('cloudProjects.settings.agents.restore', "Restore Default"), async () => {
				const { confirmed } = await this.dialogService.confirm({
					type: 'warning',
					message: localize('cloudProjects.settings.agents.restore.message', "Restore the default instructions for {0}?", agentName),
					detail: localize('cloudProjects.settings.agents.restore.detail', "Your instructions for this agent are replaced."),
					primaryButton: localize({ key: 'cloudProjects.settings.agents.restore.confirm', comment: ['&& denotes a mnemonic'] }, "&&Restore"),
				});
				if (confirmed) {
					if (this._projectId() === projectId) {
						this._agentDrafts.delete(agent.role);
					}
					this._keepText(projectId, `agent:${agent.role}`, baseline, undefined);
					await this._runAgent(model.restoreDefault(agent.role));
				}
			}, { secondary: true, enabled: editable && agent.customized !== false });
			const update = () => {
				const draft = box.value;
				if (draft === baseline) {
					this._agentDrafts.delete(agent.role);
				} else {
					this._agentDrafts.set(agent.role, draft);
				}
				this._keepText(projectId, `agent:${agent.role}`, baseline, draft === baseline ? undefined : draft);
				const message = model.validatePrompt(draft);
				counter.textContent = localize('cloudProjects.settings.agents.count', "{0} of {1} bytes", getCloudProjectsUtf8ByteLength(draft).toLocaleString(), model.maxPromptBytes.toLocaleString());
				error.setAttribute('role', 'alert');
				error.textContent = message ?? '';
				save.enabled = editable && draft !== baseline && !message && !!agent.revisionId;
			};
			this._content.add(box.onDidChange(update));
			update();
			if (!editable) {
				box.disable();
			}
		}
	}

	private _runAgent(operation: Promise<CloudProjectSettingsWriteOutcome>): Promise<CloudProjectSettingsWriteOutcome> {
		return this._run(operation);
	}

	private _renderConnectors(page: HTMLElement, model: CloudProjectConnectorsModel): void {
		const section = this._section(page, localize('cloudProjects.account.connectors', "Connectors"), localize('cloudProjects.account.connectors.description', "Services your projects can use."));
		const state = model.state;
		if (state.kind !== 'ready') {
			this._renderState(section, state, () => model.load({ showLoading: true }));
			return;
		}
		if (model.blocked) {
			this._notice(section, model.blockedMessage ?? '', true);
		}
		if (!state.data.length) {
			dom.append(section, dom.$('p.muted')).textContent = localize('cloudProjects.account.connectors.none', "No connectors are available.");
		}
		const editable = model.editable && !model.busy;
		for (const connector of state.data) {
			const connectorName = connector.displayName ?? connector.name;
			const row = dom.append(section, dom.$('.row'));
			row.setAttribute('role', 'group');
			row.setAttribute('aria-label', connectorName);
			dom.append(row, dom.$('strong')).textContent = connectorName;
			dom.append(row, dom.$('span.muted')).textContent = connector.connected === undefined
				? (connector.status ?? localize('cloudProjects.account.connectors.unknown', "Status unknown"))
				: connector.connected
					? localize('cloudProjects.account.connectors.connected', "Connected")
					: localize('cloudProjects.account.connectors.notConnected', "Not connected");
			if (connector.description) {
				dom.append(section, dom.$('p.muted')).textContent = connector.description;
			}
			if (connector.connected) {
				this._button(row, localize('cloudProjects.account.connectors.disconnect', "Disconnect"), async () => {
					const { confirmed } = await this.dialogService.confirm({
						type: 'warning',
						message: localize('cloudProjects.account.connectors.disconnect.message', "Disconnect {0}?", connectorName),
						detail: localize('cloudProjects.account.connectors.disconnect.detail', "Projects will no longer be able to use it."),
						primaryButton: localize({ key: 'cloudProjects.account.connectors.disconnect.confirm', comment: ['&& denotes a mnemonic'] }, "&&Disconnect"),
					});
					if (confirmed) {
						await this._run(model.disconnect(connector.name));
					}
				}, { secondary: true, enabled: editable });
			} else if (connector.connected === false) {
				this._button(row, localize('cloudProjects.account.connectors.connect', "Connect"), () => this._run(model.connect(connector.name)), { enabled: editable });
			}
			const consentUrl = model.getConsentUrl(connector.name);
			if (consentUrl) {
				dom.append(section, dom.$('p.muted')).textContent = localize('cloudProjects.account.connectors.consent', "Finish connecting {0} on its website, then refresh.", connectorName);
				this._button(section, localize('cloudProjects.account.connectors.openConsent', "Open Authorization Page"), async () => {
					model.clearConsent(connector.name);
					await this.openerService.open(consentUrl, { openExternal: true });
					this._render();
				}, { secondary: true });
			}
		}
		this._button(section, localize('cloudProjects.account.connectors.refresh', "Refresh Connectors"), () => model.load({ showLoading: false }), { secondary: true, enabled: !model.busy });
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
		const settings = state.settings;
		const editable = model.writable && !model.busy && settings.status === 'ready';

		if (settings.status === 'notSetUp') {
			this._notice(page, localize('cloudProjects.account.notSetUp', "Cloud Projects hasn't set up your account settings yet. Connect a repository first."));
		} else if (settings.status === 'incomplete') {
			const incomplete = dom.append(page, dom.$('.section'));
			this._notice(incomplete, localize('cloudProjects.account.incomplete', "Cloud Projects returned incomplete defaults. Reload them before making changes."), true);
			this._button(incomplete, localize('cloudProjects.account.reload', "Reload Defaults"), () => this._reload(false), { secondary: true });
		}
		this._renderCaps(page, model, settings, editable && settings.status === 'ready');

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

		this._renderEnvironments(page, model, state.environments, model.writable && !model.busy);
		if (this._connectorsModel) {
			this._renderConnectors(page, this._connectorsModel);
		}
	}

	private _renderCaps(page: HTMLElement, model: CloudProjectsAccountSettingsModel, settings: ICloudProjectsAccountSettings, editable: boolean): void {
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
		const shown = environments.environments.filter(environment => isShownCloudProjectsEnvironmentKind(environment.kind));
		dom.append(section, dom.$('p.muted')).textContent = localize('cloudProjects.account.environments.sandboxes', "GitHub sandboxes are always available.");
		if (environments.statusUnavailable) {
			dom.append(section, dom.$('p.muted')).textContent = localize('cloudProjects.account.environments.statusUnavailable', "Environment statuses are unknown right now.");
		}
		if (model.generationChanged) {
			this._notice(section, localize('cloudProjects.account.environments.changed', "The enabled environments changed elsewhere."), true);
			this._button(section, localize('cloudProjects.account.environments.adopt', "Use Current Selection"), () => {
				this._enabledEnvironmentsDraft = undefined;
				model.acknowledgeGenerationChange();
			}, { secondary: true });
		}
		if (model.ineligibleRefused) {
			this._notice(section, localize('cloudProjects.account.environments.notEligible', "Some of the selected environments aren't eligible. Save again to leave out the ones that aren't."), true);
		}
		if (!shown.length) {
			dom.append(section, dom.$('.muted')).textContent = localize('cloudProjects.account.environments.none', "No environments.");
			return;
		}
		if (environments.generation === undefined && shown.every(environment => environment.enabled === undefined)) {
			// Which environments are enabled isn't reported, so no checkbox is shown that would claim they are all off.
			dom.append(section, dom.$('p.muted')).textContent = localize('cloudProjects.account.environments.selectionUnknown', "Which environments are enabled isn't reported right now.");
			const plain = dom.append(section, dom.$('ul'));
			for (const environment of shown) {
				dom.append(plain, dom.$('li')).textContent = environment.name;
			}
			return;
		}
		const enabled = new Set(this._enabledEnvironmentsDraft ?? shown.filter(environment => environment.enabled).map(environment => environment.environmentId));
		const list = dom.append(section, dom.$('ul'));
		for (const environment of shown) {
			const item = dom.append(list, dom.$('li'));
			const kind = environment.kind === 'user-codespace' ? localize('cloudProjects.account.environments.codespace', "Codespace") : localize('cloudProjects.account.environments.local', "Local");
			const status = environments.statusUnavailable || !environment.status ? undefined : describeEnvironmentStatus(environment.status);
			const label = status ? localize('cloudProjects.account.environments.labelWithStatus', "{0} ({1}, {2})", environment.name, kind, status) : localize('cloudProjects.account.environments.label', "{0} ({1})", environment.name, kind);
			const box = this._content.add(new Checkbox(label, enabled.has(environment.environmentId), defaultCheckboxStyles));
			item.appendChild(box.domNode);
			dom.append(item, dom.$('span')).textContent = label;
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

	private async _confirmStop(): Promise<boolean> {
		const { confirmed } = await this.dialogService.confirm({
			type: 'warning',
			message: localize('cloudProjects.settings.stop.confirm.message', "Stop this project?"),
			detail: localize('cloudProjects.settings.stop.confirm.detail', "Stopping the project stops its running sessions, and no new sessions start until you resume it."),
			primaryButton: localize({ key: 'cloudProjects.settings.stop.confirm.button', comment: ['&& denotes a mnemonic'] }, "&&Stop"),
		});
		return confirmed;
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

	private _button(parent: HTMLElement, label: string, run: () => unknown, options: { readonly secondary?: boolean; readonly enabled?: boolean } = {}): Button {
		const button = this._content.add(new Button(parent, { ...defaultButtonStyles, secondary: options.secondary }));
		button.label = label;
		button.enabled = options.enabled ?? true;
		this._content.add(button.onDidClick(() => void run()));
		return button;
	}
}
