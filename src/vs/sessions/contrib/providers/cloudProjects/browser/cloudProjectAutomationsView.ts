/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { status } from '../../../../../base/browser/ui/aria/aria.js';
import { Button } from '../../../../../base/browser/ui/button/button.js';
import { IAction, Separator, toAction } from '../../../../../base/common/actions.js';
import { disposableTimeout } from '../../../../../base/common/async.js';
import { Disposable, DisposableStore, MutableDisposable } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { IDefaultAccountService } from '../../../../../platform/defaultAccount/common/defaultAccount.js';
import { IContextMenuService } from '../../../../../platform/contextview/browser/contextView.js';
import { IDialogService } from '../../../../../platform/dialogs/common/dialogs.js';
import { IInstantiationService } from '../../../../../platform/instantiation/common/instantiation.js';
import { INotificationService } from '../../../../../platform/notification/common/notification.js';
import { defaultButtonStyles } from '../../../../../platform/theme/browser/defaultStyles.js';
import { IQuickInputService, IQuickPickItem } from '../../../../../platform/quickinput/common/quickInput.js';
import { IOpenerService } from '../../../../../platform/opener/common/opener.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import {
	canStopCloudProjectAutomationRun, isCloudProjectAutomationCreatedBy,
	CloudProjectAutomationHistoryState,
	CloudProjectAutomationProposalDetailState,
	AUTOMATION_INSIGHTS_DAYS,
	CloudProjectAutomationsModel,
	describeCloudProjectTrigger,
	getAutomationKey,
	getCloudProjectRunOutputLabel,
	shouldRestoreFocusAfterMenu,
} from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutomationsModel.js';
import { describeCloudProjectRunProblem, isCloudProjectRunFailure } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsRunOutcomes.js';
import { classifyCloudProjectRevision, diffCloudProjectListValues, ICloudProjectAutomation, ICloudProjectAutomationInput, ICloudProjectAutomationOriginal, ICloudProjectAutomationProposal, ICloudProjectAutomationRun } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutomationsTypes.js';
import { sanitizeCloudProjectsText } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsDataModels.js';
import { CloudProjectCondition, getCloudProjectCondition } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsModel.js';
import { CloudProjectsWriteStatus, ICloudProjectsWriteUi } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsWriteRunner.js';
import { applyCloudProjectTemplate, CloudProjectTemplateApplyStatus, CloudProjectTemplateCommandIds, describeCloudProjectTemplateResults, ICloudProjectTemplate } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsTemplates.js';
import { CloudProjectAutomationForm, ICloudProjectAutomationFormDraft } from './cloudProjectAutomationForm.js';
import { ICloudProjectsDraftsService } from './cloudProjectsDraftsService.js';
import { findCloudProjectElements, relativeTime } from './cloudProjectViewUtils.js';
import { buildCloudProjectAccessibleText, describeCloudProjectProposalChangesText } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAccessibility.js';
import { setCloudProjectAccessibleText } from './cloudProjectsAccessibleText.js';
import { CloudProjectAutomationCredentialsPanel } from './cloudProjectAutomationCredentialsPanel.js';

/** What started a run, in plain words. A value this client does not know is shown as the service sent it. */
function describeRunOrigin(origin: string): string {
	switch (origin) {
		case 'cron': return localize('cloudProjects.automations.origin.schedule', "Schedule");
		case 'manual': return localize('cloudProjects.automations.origin.manual', "Manual");
		case 'event': return localize('cloudProjects.automations.origin.event', "Event");
		case 'unknown': return localize('cloudProjects.automations.origin.unknown', "Unknown Trigger");
		default: return sanitizeCloudProjectsText(origin);
	}
}

function formatTime(value: string | undefined): string | undefined {
	if (!value) {
		return undefined;
	}
	const date = new Date(value);
	return Number.isNaN(date.getTime()) ? undefined : date.toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' });
}

/** The outcome, or while a run is active its state. Both are open sets, so an unknown value is shown as it is. */
function describeRunStatus(state: string | undefined, outcome: string | undefined): string {
	switch (outcome ?? state) {
		case undefined:
		case '':
			return localize('cloudProjects.automations.run.never', "Never run");
		case 'completed':
			return localize('cloudProjects.automations.run.succeeded', "Completed");
		case 'failed':
			return localize('cloudProjects.automations.run.failed', "Failed");
		case 'running':
		case 'started':
			return localize('cloudProjects.automations.run.running', "Running");
		case 'queued':
			return localize('cloudProjects.automations.run.queued', "Queued");
		case 'blocked':
			return localize('cloudProjects.automations.run.blocked', "Blocked");
		case 'cancelled':
			return localize('cloudProjects.automations.run.cancelled', "Cancelled");
		case 'skipped':
			return localize('cloudProjects.automations.run.skipped', "Skipped");
		default:
			return outcome ?? state ?? '';
	}
}

/** The state of the check that guards a proposal. The set is open, so an unknown value is made readable instead of hidden. */
function describeGate(value: string): string {
	switch (value) {
		case 'observing': return localize('cloudProjects.automations.gate.observing', "Check: watching results");
		case 'pending': return localize('cloudProjects.automations.gate.pending', "Check: waiting");
		case 'passed':
		case 'success':
		case 'succeeded': return localize('cloudProjects.automations.gate.passed', "Check: passed");
		case 'failed':
		case 'failure': return localize('cloudProjects.automations.gate.failed', "Check: failed");
		case 'skipped': return localize('cloudProjects.automations.gate.skipped', "Check: skipped");
		case 'cancelled': return localize('cloudProjects.automations.gate.cancelled', "Check: cancelled");
		case 'timed_out': return localize('cloudProjects.automations.gate.timedOut', "Check: timed out");
		case 'unavailable': return localize('cloudProjects.automations.gate.unavailable', "Check: unavailable");
		default: return localize('cloudProjects.automations.gate.other', "Check: {0}", sanitizeCloudProjectsText(value.replace(/[_-]+/g, ' ').toLowerCase(), 40));
	}
}

function describeChangeField(field: string): string {
	switch (field) {
		case 'name': return localize('cloudProjects.automations.field.name', "Name");
		case 'triggers': return localize('cloudProjects.automations.field.schedule', "Triggers");
		case 'prompt': return localize('cloudProjects.automations.field.prompt', "Instructions");
		case 'enabled': return localize('cloudProjects.automations.field.enabled', "Enabled");
		case 'tags': return localize('cloudProjects.automations.field.tags', "Tags");
		case 'modelId': return localize('cloudProjects.automations.field.model', "Model");
		case 'reasoningEffort': return localize('cloudProjects.automations.field.reasoningEffort', "Reasoning effort");
		case 'agent': return localize('cloudProjects.automations.field.agent', "Agent");
		case 'tools': return localize('cloudProjects.automations.field.tools', "Tools");
		case 'responsibilityTargets': return localize('cloudProjects.automations.field.continueSession', "Continue in the same session");
		case 'maxConcurrentRuns': return localize('cloudProjects.automations.field.maxConcurrentRuns', "Concurrent runs");
		case 'configUpdatePolicy': return localize('cloudProjects.automations.field.configUpdatePolicy', "Configuration updates");
		default: return field;
	}
}

/** The Automations of one project: the list, proposals from the coordinator, run history and the form. */
export class CloudProjectAutomationsView extends Disposable {

	private readonly _model: CloudProjectAutomationsModel;
	private readonly _list: HTMLElement;
	private readonly _formContainer: HTMLElement;
	private readonly _newButton: Button | undefined;
	private readonly _templateButton: Button | undefined;
	/** Identifiers of template requests that were not confirmed, so adding again sends the same request. */
	private readonly _templateCommandIds = new CloudProjectTemplateCommandIds();
	private readonly _rowStore = this._register(new DisposableStore());
	private readonly _form = this._register(new MutableDisposable<CloudProjectAutomationForm>());
	private readonly _credentialsPanel = this._register(new MutableDisposable<CloudProjectAutomationCredentialsPanel>());
	private readonly _buttons = new Map<string, Button>();
	private readonly _expandedHistory = new Set<string>();
	private readonly _expandedChanges = new Set<string>();
	private readonly _expandedInsights = new Set<string>();
	private readonly _expandedRevisions = new Set<string>();
	private readonly _runStatusFilter = new Map<string, string>();
	private readonly _runOriginFilter = new Map<string, string>();
	private readonly _expandedRuns = new Set<string>();
	private _currentUserId: string | undefined;
	private _editing: { readonly automation: ICloudProjectAutomation | undefined } | undefined;
	private _draftHandled = false;

	constructor(
		container: HTMLElement,
		private readonly _project: ICloudProject,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IDialogService private readonly _dialogService: IDialogService,
		@INotificationService private readonly _notificationService: INotificationService,
		@IInstantiationService private readonly _instantiationService: IInstantiationService,
		@IOpenerService private readonly _openerService: IOpenerService,
		@IContextMenuService private readonly _contextMenuService: IContextMenuService,
		@IDefaultAccountService private readonly _defaultAccountService: IDefaultAccountService,
		@IQuickInputService private readonly _quickInputService: IQuickInputService,
		@ICloudProjectsDraftsService private readonly _drafts: ICloudProjectsDraftsService,
	) {
		super();

		const ui: ICloudProjectsWriteUi = {
			confirmRetryAfterUnknownOutcome: async actionLabel => (await this._dialogService.confirm({
				type: 'warning',
				message: localize('cloudProjects.automations.unknownOutcome.message', "The result of \"{0}\" is unknown.", actionLabel),
				detail: localize('cloudProjects.automations.unknownOutcome.detail', "The connection failed before the service answered, so the change may or may not have been applied. Retrying sends the same request again, which the service applies at most once."),
				primaryButton: localize({ key: 'cloudProjects.automations.unknownOutcome.retry', comment: ['&& denotes a mnemonic'] }, "&&Retry"),
				cancelButton: localize('cloudProjects.automations.unknownOutcome.check', "Check First"),
			})).confirmed,
			showError: message => this._notificationService.error(message),
		};
		this._model = this._register(new CloudProjectAutomationsModel(_project.projectId, () => this._currentProject.repositories.repositories.map(repository => repository.repositoryId), this._cloudProjectsService.automations, ui));

		const root = dom.append(container, dom.$('.cloud-project-automations'));
		const header = dom.append(root, dom.$('.automations-header'));
		dom.append(header, dom.$('h1.automations-title', undefined, localize('cloudProjects.automations.title', "Automations")));
		dom.append(header, dom.$('.automations-project', undefined, _project.name));
		const headerActions = dom.append(header, dom.$('.automations-header-actions'));
		if (this._model.canAuthor) {
			this._newButton = this._register(new Button(headerActions, { ...defaultButtonStyles }));
			this._newButton.label = localize('cloudProjects.automations.new', "New Automation");
			this._register(this._newButton.onDidClick(() => void this._openForm(undefined)));
		}
		if (this._cloudProjectsService.automations.templates) {
			this._templateButton = this._register(new Button(headerActions, { ...defaultButtonStyles, secondary: true }));
			this._templateButton.label = localize('cloudProjects.templates.add', "Add from Template");
			this._register(this._templateButton.onDidClick(() => void this._addFromTemplate()));
		}
		const refresh = this._register(new Button(headerActions, { ...defaultButtonStyles, secondary: true }));
		refresh.label = localize('cloudProjects.automations.refresh', "Refresh");
		this._register(refresh.onDidClick(() => void this._model.refresh({ showLoading: true })));

		this._list = dom.append(root, dom.$('.automations-list-container'));
		this._formContainer = dom.append(root, dom.$('.automations-form-container'));
		this._formContainer.style.display = 'none';

		this._register(this._model.onDidChange(() => {
			this._render();
			this._restoreDraft();
		}));
		this._register(this._cloudProjectsService.model.onDidChange(() => this._render()));
		this._render();
		void this._model.refresh({ showLoading: true });
		this._restoreDraft();
		void this._defaultAccountService.getDefaultAccount().then(account => {
			if (!this._store.isDisposed && account?.accountId !== this._currentUserId) {
				this._currentUserId = account?.accountId;
				this._render();
			}
		}, () => undefined);
	}

	focus(): void {
		if (this._form.value) {
			this._form.value.focus();
		} else {
			this._buttons.values().next().value?.focus();
		}
	}

	/** Catches up when the tab is shown again; the form being filled in stays. */
	reveal(): void {
		if (!this._form.value) {
			void this._model.refresh();
		}
	}

	/** Whether the service allows this account to change the project. Reading stays available either way. */
	private get _readOnly(): boolean {
		return !this._cloudProjectsService.model.writable;
	}

	private get _currentProject(): ICloudProject {
		const state = this._cloudProjectsService.model.state;
		if (state.kind === 'ready') {
			return [...state.projects, ...state.shared].find(candidate => candidate.projectId === this._project.projectId) ?? this._project;
		}
		return this._project;
	}

	override dispose(): void {
		// The form is kept in memory for when this page is shown again, for example after another chat was shown. Credentials never are.
		const form = this._form.value;
		if (form && !this._store.isDisposed) {
			const automation = this._editing?.automation;
			const draft: ICloudProjectAutomationFormDraft = form.getDraft();
			this._drafts.set(this._project.projectId, 'automationForm', 'form', { version: automation?.revisionId ?? 'new', value: { automationKey: automation && getAutomationKey(automation), draft } });
		}
		super.dispose();
	}

	/** Opens the form that was being filled in when this page was last closed, unless what it edits was changed or removed since. */
	private _restoreDraft(): void {
		if (this._draftHandled) {
			return;
		}
		const stored = this._drafts.get<{ readonly automationKey: string | undefined; readonly draft: ICloudProjectAutomationFormDraft }>(this._project.projectId, 'automationForm', 'form');
		if (!stored) {
			this._draftHandled = true;
			return;
		}
		const key = stored.value.automationKey;
		if (key === undefined) {
			this._draftHandled = true;
			void this._openForm(undefined, stored.value.draft, false);
			return;
		}
		const state = this._model.state;
		if (state.kind !== 'ready') {
			return;
		}
		this._draftHandled = true;
		const automation = state.automations.find(candidate => getAutomationKey(candidate) === key);
		if (automation && automation.revisionId === stored.version) {
			void this._openForm(automation, stored.value.draft, false);
		} else {
			this._drafts.delete(this._project.projectId, 'automationForm', 'form');
		}
	}

	private async _openForm(automation: ICloudProjectAutomation | undefined, draft?: ICloudProjectAutomationFormDraft, focus = true): Promise<void> {
		if (this._readOnly || !this._model.canAuthor) {
			return;
		}
		let original: ICloudProjectAutomationOriginal | undefined;
		if (automation) {
			try {
				const details = await this._cloudProjectsService.automations.getAutomation(automation.repositoryId, automation.automationId);
				original = { name: automation.name, triggers: automation.triggers, prompt: details.prompt, modelId: details.modelId, reasoningEffort: details.reasoningEffort };
			} catch (error) {
				this._notificationService.error(error instanceof Error ? error.message : String(error));
				return;
			}
		}
		this._editing = { automation };
		this._formContainer.style.display = '';
		this._list.style.display = 'none';
		dom.clearNode(this._formContainer);
		this._form.value = this._instantiationService.createInstance(CloudProjectAutomationForm, this._formContainer, this._currentProject, automation, original, {
			save: async (input: ICloudProjectAutomationInput) => {
				// After a conflict the list is read again; the next save is then based on the current version while the form keeps what was typed.
				const current = automation && this._model.state.kind === 'ready'
					? this._model.state.automations.find(candidate => getAutomationKey(candidate) === getAutomationKey(automation)) ?? automation
					: undefined;
				const result = await this._model.save(input, current, original);
				if (result.status === CloudProjectsWriteStatus.Succeeded) {
					status(localize('cloudProjects.automations.saved', "Automation saved."));
					this._closeForm();
					return true;
				}
				return false;
			},
			validateTriggers: this._model.canValidateTriggers ? (repositoryId, triggers) => this._model.validateTriggers(repositoryId, triggers, automation?.automationId) : undefined,
			getModels: () => this._model.listModels(),
			getTriggerCatalog: () => this._model.getTriggerCatalog(),
			cancel: () => this._closeForm(),
		}, draft);
		if (focus) {
			this._form.value.focus();
		}
		this._render();
	}

	/** Chooses a template and the repositories, confirms, then applies it. Nothing is sent before the confirmation. */
	private async _addFromTemplate(): Promise<void> {
		const provider = this._cloudProjectsService.automations.templates;
		if (!provider || this._readOnly) {
			return;
		}
		const trigger = this._templateButton ?? this._buttons.get('emptyTemplate');
		try {
			let templates: readonly ICloudProjectTemplate[];
			try {
				templates = await provider.list();
			} catch (error) {
				this._notificationService.error(localize('cloudProjects.templates.loadFailed', "Templates could not be loaded: {0}", error instanceof Error ? error.message : String(error)));
				return;
			}
			if (!templates.length) {
				this._notificationService.info(localize('cloudProjects.templates.none', "No templates are available."));
				return;
			}
			const picked = await this._quickInputService.pick(templates.map((template): IQuickPickItem & { readonly template: ICloudProjectTemplate } => ({
				label: template.title,
				detail: template.description || undefined,
				description: template.adds.length ? localize('cloudProjects.templates.adds', "Adds: {0}", template.adds.join(', ')) : undefined,
				template,
			})), { placeHolder: localize('cloudProjects.templates.choose', "Choose a template to add") });
			if (!picked) {
				return;
			}
			const template = picked.template;
			const repositories = this._currentProject.repositories.repositories;
			if (!repositories.length) {
				this._notificationService.info(localize('cloudProjects.templates.noRepositories', "Add a repository to the project before adding a template."));
				return;
			}
			let chosen = repositories;
			if (repositories.length > 1) {
				const selection = await this._quickInputService.pick(repositories.map((repository): IQuickPickItem & { readonly repositoryId: string } => ({ label: sanitizeCloudProjectsText(repository.fullName || repository.repositoryId, 120), repositoryId: repository.repositoryId })), {
					canPickMany: true,
					placeHolder: localize('cloudProjects.templates.chooseRepositories', "Choose the repositories to add \"{0}\" to", template.title),
				});
				if (!selection?.length) {
					return;
				}
				chosen = repositories.filter(repository => selection.some(item => item.repositoryId === repository.repositoryId));
			}
			const names = chosen.map(repository => sanitizeCloudProjectsText(repository.fullName || repository.repositoryId, 120)).join(', ');
			const confirmation = await this._dialogService.confirm({
				message: localize('cloudProjects.templates.confirm.message', "Add the template \"{0}\"?", template.title),
				detail: localize('cloudProjects.templates.confirm.detail', "Repositories: {0}. Its automations stay turned off unless you turn them on below.", names),
				checkbox: { label: localize('cloudProjects.templates.confirm.enable', "Turn on its automations"), checked: false },
				primaryButton: localize({ key: 'cloudProjects.templates.confirm.add', comment: ['&& denotes a mnemonic'] }, "&&Add Template"),
			});
			if (!confirmation.confirmed) {
				return;
			}
			const enable = confirmation.checkboxChecked === true;
			const commandIds = this._templateCommandIds.get(template, enable);
			const ui: ICloudProjectsWriteUi = {
				confirmRetryAfterUnknownOutcome: async actionLabel => (await this._dialogService.confirm({
					type: 'warning',
					message: localize('cloudProjects.templates.unknownOutcome.message', "The result of adding \"{0}\" is unknown.", actionLabel),
					detail: localize('cloudProjects.templates.unknownOutcome.detail', "The connection failed before the service answered, so the template may or may not have been added. Retrying sends the same request again, which the service applies at most once."),
					primaryButton: localize({ key: 'cloudProjects.templates.unknownOutcome.retry', comment: ['&& denotes a mnemonic'] }, "&&Retry"),
					cancelButton: localize('cloudProjects.templates.unknownOutcome.check', "Check First"),
				})).confirmed,
				showError: () => undefined,
			};
			const results = await applyCloudProjectTemplate(provider, ui, this._project.projectId, template, chosen, { enable }, commandIds);
			const summary = describeCloudProjectTemplateResults(template, results);
			const text = summary.lines.join('\n');
			status(summary.lines.join(' '));
			if (summary.needsAttention) {
				this._notificationService.warn(text);
			} else {
				this._notificationService.info(text);
			}
			if (results.some(result => result.status === CloudProjectTemplateApplyStatus.Applied || result.status === CloudProjectTemplateApplyStatus.AlreadyApplied || result.status === CloudProjectTemplateApplyStatus.Unknown)) {
				await this._model.refresh();
			}
		} finally {
			if (!this._store.isDisposed) {
				(trigger && trigger.element.isConnected ? trigger : this._templateButton ?? this._buttons.get('emptyTemplate'))?.focus();
			}
		}
	}

	private _openCredentials(automation: ICloudProjectAutomation): void {
		this._editing = { automation };
		this._formContainer.style.display = '';
		this._list.style.display = 'none';
		dom.clearNode(this._formContainer);
		this._credentialsPanel.value = this._instantiationService.createInstance(CloudProjectAutomationCredentialsPanel, this._formContainer, automation, this._model, () => this._closeForm());
		this._credentialsPanel.value.focus();
		this._render();
	}

	private _closeForm(): void {
		if (this._form.value) {
			this._drafts.delete(this._project.projectId, 'automationForm', 'form');
		}
		this._editing = undefined;
		this._form.clear();
		this._credentialsPanel.clear();
		dom.clearNode(this._formContainer);
		this._formContainer.style.display = 'none';
		this._list.style.display = '';
		this._render();
		this.focus();
	}

	private _render(): void {
		const readOnly = this._readOnly;
		if (this._newButton) {
			this._newButton.enabled = !readOnly && !this._editing;
		}
		if (this._templateButton) {
			this._templateButton.enabled = !readOnly && !this._editing;
		}
		if (this._editing) {
			return;
		}
		const active = dom.getActiveElement();
		const focusedKey = [...this._buttons].find(([, button]) => button.element === active)?.[0];
		this._rowStore.clear();
		this._buttons.clear();
		dom.clearNode(this._list);

		const condition = getCloudProjectCondition(this._currentProject);
		if (readOnly) {
			this._message(localize('cloudProjects.automations.readOnly', "Your account can only view automations. Creating, changing and running them is turned off."));
		}
		if (condition === CloudProjectCondition.Stopped) {
			this._message(localize('cloudProjects.automations.stopped', "This project is stopped, so its automations are paused."));
		}

		const state = this._model.state;
		switch (state.kind) {
			case 'loading':
				this._message(localize('cloudProjects.automations.loading', "Loading automations…"), 'loading');
				break;
			case 'notAuthorized':
				this._errorState(localize('cloudProjects.automations.notAuthorized', "You are not authorized to see the automations of this project. Check that your signed-in GitHub account has access."));
				break;
			case 'error':
				this._errorState(state.message);
				break;
			case 'ready':
				if (state.partial) {
					this._message(localize('cloudProjects.automations.partial', "Some repositories could not be read, so this list may be incomplete."));
				}
				if (!state.executionEnabled) {
					this._message(localize('cloudProjects.automations.executionOff', "Cloud Projects is not starting runs right now, so automations cannot be run by hand either."));
				}
				if (state.proposalsPartial) {
					this._message(localize('cloudProjects.automations.proposalsPartial', "Some proposals could not be read, so that list may be incomplete."));
				}
				if (state.proposalsUnavailable) {
					this._message(localize('cloudProjects.automations.proposalsUnavailable', "Proposals could not be loaded. Refresh to try again."));
				}
				if (state.proposals.length) {
					this._renderProposals(state.proposals);
				}
				if (!state.automations.length) {
					const empty = this._message(localize('cloudProjects.automations.empty', "This project has no automations yet. An automation is a saved set of instructions that starts a run on a schedule or when something happens in a repository."), 'empty');
					if (this._model.canAuthor && !readOnly) {
						const create = this._rowStore.add(new Button(empty, { ...defaultButtonStyles }));
						create.label = localize('cloudProjects.automations.new', "New Automation");
						this._buttons.set('emptyNew', create);
						this._rowStore.add(create.onDidClick(() => void this._openForm(undefined)));
					}
					if (this._cloudProjectsService.automations.templates && !readOnly) {
						const fromTemplate = this._rowStore.add(new Button(empty, { ...defaultButtonStyles, secondary: true }));
						fromTemplate.label = localize('cloudProjects.templates.add', "Add from Template");
						this._buttons.set('emptyTemplate', fromTemplate);
						this._rowStore.add(fromTemplate.onDidClick(() => void this._addFromTemplate()));
					}
				} else {
					this._renderAutomations(state.automations, state.executionEnabled);
				}
				break;
		}
		if (focusedKey) {
			this._buttons.get(focusedKey)?.focus();
		}
	}

	private _message(text: string, kind?: string): HTMLElement {
		return dom.append(this._list, dom.$(`.automations-message${kind ? '.' + kind : ''}`, { role: 'status' }, text));
	}

	private _errorState(message: string): void {
		const element = dom.append(this._list, dom.$('.automations-message.error', { role: 'alert' }));
		dom.append(element, dom.$('span', undefined, message));
		const retry = this._rowStore.add(new Button(element, { ...defaultButtonStyles, secondary: true }));
		retry.label = localize('cloudProjects.automations.retry', "Retry");
		this._rowStore.add(retry.onDidClick(() => void this._model.refresh({ showLoading: true })));
	}

	private _button(parent: HTMLElement, label: string, key: string, onClick: () => void, options: { readonly disabled?: boolean; readonly secondary?: boolean; readonly pressed?: boolean } = {}): Button {
		const button = this._rowStore.add(new Button(parent, { ...defaultButtonStyles, secondary: options.secondary ?? true, small: true }));
		button.label = label;
		button.enabled = !options.disabled;
		if (options.pressed !== undefined) {
			button.element.setAttribute('aria-pressed', String(options.pressed));
		}
		this._buttons.set(key, button);
		this._rowStore.add(button.onDidClick(onClick));
		return button;
	}

	private _renderProposals(proposals: readonly ICloudProjectAutomationProposal[]): void {
		const section = dom.append(this._list, dom.$('section.automations-section'));
		dom.append(section, dom.$('h2', undefined, localize('cloudProjects.automations.proposals', "Proposed Changes")));
		dom.append(section, dom.$('.automation-note', undefined, localize('cloudProjects.automations.proposals.approval', "Proposals are approved on GitHub, not here. You can review a proposal's changes or dismiss it.")));
		const list = dom.append(section, dom.$('ul.automations-items', { role: 'list' }));
		for (const proposal of proposals) {
			const item = dom.append(list, dom.$('li.automation-item.proposal', { role: 'listitem' }));
			const line = dom.append(item, dom.$('.automation-line'));
			dom.append(line, dom.$('span.automation-name', undefined, proposal.name ?? proposal.automationId));
			dom.append(line, dom.$('span.automation-badge', undefined, proposal.isNew
				? localize('cloudProjects.automations.proposal.create', "New")
				: localize('cloudProjects.automations.proposal.update', "Change")));
			if (proposal.gate) {
				dom.append(line, dom.$('span.automation-badge', undefined, describeGate(proposal.gate.outcome ?? proposal.gate.state)));
			}
			if (proposal.reason) {
				dom.append(item, dom.$('.automation-note', undefined, proposal.reason));
			}
			const actions = dom.append(item, dom.$('.automation-actions'));
			const busy = this._model.isBusy(proposal.proposalId);
			const expanded = this._expandedChanges.has(proposal.proposalId);
			this._button(actions, expanded ? localize('cloudProjects.automations.proposal.hideChanges', "Hide Changes") : localize('cloudProjects.automations.proposal.viewChanges', "View Changes"), `changes:${proposal.proposalId}`, () => {
				if (this._expandedChanges.delete(proposal.proposalId)) {
					this._render();
					return;
				}
				this._expandedChanges.add(proposal.proposalId);
				void this._model.loadProposalDetail(proposal);
			});
			const repository = this._currentProject.repositories.repositories.find(candidate => candidate.repositoryId === proposal.repositoryId);
			if (repository) {
				this._button(actions, localize('cloudProjects.automations.proposal.openRepository', "Open on GitHub"), `open:${proposal.proposalId}`, () => void this._openerService.open(`https://github.com/${repository.fullName.split('/').map(encodeURIComponent).join('/')}`));
			}
			this._button(actions, localize('cloudProjects.automations.proposal.dismiss', "Dismiss"), `dismiss:${proposal.proposalId}`, () => void this._dismiss(proposal), { disabled: busy || this._readOnly });
			if (expanded) {
				this._renderChanges(item, this._model.getProposalDetail(proposal));
			}
		}
	}

	private _renderChanges(parent: HTMLElement, state: CloudProjectAutomationProposalDetailState | undefined): void {
		if (!state || state.kind === 'loading') {
			dom.append(parent, dom.$('.automation-note', { role: 'status' }, localize('cloudProjects.automations.changes.loading', "Loading changes…")));
			return;
		}
		if (state.kind === 'error') {
			dom.append(parent, dom.$('.automation-note.error', { role: 'alert' }, state.message));
			return;
		}
		const { detail } = state;
		if (detail.truncated) {
			dom.append(parent, dom.$('.automation-note', { role: 'status' }, localize('cloudProjects.automations.changes.truncated', "This proposal is larger than can be shown here, so some values are unavailable. Review it on GitHub.")));
		}
		if (!detail.comparisonComplete) {
			dom.append(parent, dom.$('.automation-note', undefined, localize('cloudProjects.automations.changes.incomplete', "The current automation could not be compared with this proposal, so only the proposed values may be shown.")));
		}
		const unavailable = localize('cloudProjects.automations.changes.unavailable', "(unavailable)");
		const comparisonText = () => buildCloudProjectAccessibleText(detail.proposal.name ?? detail.proposal.automationId, describeCloudProjectProposalChangesText(detail));
		setCloudProjectAccessibleText(parent, `proposal:${detail.proposal.proposalId}`, comparisonText);
		const none = localize('cloudProjects.automations.changes.empty', "(none)");
		const table = dom.append(parent, dom.$('table.automation-changes'));
		// The comparison can be read in the accessible view from here, so it can take focus.
		table.tabIndex = 0;
		table.setAttribute('aria-label', localize('cloudProjects.automations.changes.label', "Changes in this proposal"));
		setCloudProjectAccessibleText(table, `changes:${detail.proposal.proposalId}`, comparisonText);
		const head = dom.append(dom.append(table, dom.$('thead')), dom.$('tr'));
		for (const label of [localize('cloudProjects.automations.changes.field', "Field"), localize('cloudProjects.automations.changes.before', "Before"), localize('cloudProjects.automations.changes.after', "After")]) {
			dom.append(head, dom.$('th', { scope: 'col' }, label));
		}
		const body = dom.append(table, dom.$('tbody'));
		if (!detail.changes.length) {
			const row = dom.append(body, dom.$('tr'));
			dom.append(row, dom.$('td', { colspan: '3' }, localize('cloudProjects.automations.changes.none', "No changes to show.")));
		}
		for (const change of detail.changes) {
			const row = dom.append(body, dom.$('tr'));
			dom.append(row, dom.$('th', { scope: 'row' }, describeChangeField(change.field)));
			const diff = change.json ? diffCloudProjectListValues(change.before, change.after) : undefined;
			if (diff) {
				const cell = dom.append(row, dom.$('td', { colspan: '2' }));
				const items = dom.append(cell, dom.$('ul.automation-list-diff', { role: 'list' }));
				for (const removed of diff.removed) {
					dom.append(items, dom.$('li.removed', undefined, localize('cloudProjects.automations.changes.removed', "Removed: {0}", removed.slice(0, 500))));
				}
				for (const added of diff.added) {
					dom.append(items, dom.$('li.added', undefined, localize('cloudProjects.automations.changes.added', "Added: {0}", added.slice(0, 500))));
				}
				dom.append(items, dom.$('li.unchanged', undefined, diff.removed.length || diff.added.length
					? localize('cloudProjects.automations.changes.unchangedCount', "{0} unchanged", diff.unchanged)
					: diff.reordered
						? localize('cloudProjects.automations.changes.reordered', "Same items in a different order ({0})", diff.unchanged)
						: localize('cloudProjects.automations.changes.noItemChanges', "No items changed ({0} unchanged)", diff.unchanged)));
				continue;
			}
			dom.append(row, dom.$('td.before', undefined, change.before === undefined ? unavailable : change.before || none));
			dom.append(row, dom.$('td.after', undefined, change.after === undefined ? unavailable : change.after || none));
		}
	}

	private async _dismiss(proposal: ICloudProjectAutomationProposal): Promise<void> {
		const input = await this._dialogService.input({
			message: localize('cloudProjects.automations.proposal.dismiss.title', "Dismiss this proposal?"),
			primaryButton: localize({ key: 'cloudProjects.automations.proposal.dismiss.button', comment: ['&& denotes a mnemonic'] }, "&&Dismiss"),
			inputs: [{ placeholder: localize('cloudProjects.automations.proposal.dismiss.reason', "Reason (optional)") }],
		});
		if (!input.confirmed) {
			return;
		}
		const result = await this._model.dismiss(proposal, input.values?.[0]?.trim() || undefined);
		if (result.status === CloudProjectsWriteStatus.Succeeded) {
			this._expandedChanges.delete(proposal.proposalId);
			status(localize('cloudProjects.automations.proposal.dismissed', "Proposal dismissed."));
		}
	}

	private _renderAutomations(automations: readonly ICloudProjectAutomation[], executionEnabled: boolean): void {
		const section = dom.append(this._list, dom.$('section.automations-section'));
		dom.append(section, dom.$('h2', undefined, localize('cloudProjects.automations.listHeading', "Automations")));
		const list = dom.append(section, dom.$('ul.automations-items', { role: 'list' }));
		const readOnly = this._readOnly;
		const multipleRepositories = new Set(automations.map(automation => automation.repositoryId)).size > 1;
		for (const automation of automations) {
			const key = getAutomationKey(automation);
			const busy = this._model.isBusy(key);
			const item = dom.append(list, dom.$('li.automation-item', { role: 'listitem' }));
			const line = dom.append(item, dom.$('.automation-line'));
			dom.append(line, dom.$('span.automation-name', undefined, automation.name));
			dom.append(line, dom.$(`span.automation-badge${automation.enabled ? '.enabled' : '.disabled'}`, undefined, automation.enabled
				? localize('cloudProjects.automations.enabled', "Enabled")
				: localize('cloudProjects.automations.disabled', "Disabled")));

			const details = dom.append(item, dom.$('.automation-details'));
			const repository = multipleRepositories ? this._currentProject.repositories.repositories.find(candidate => candidate.repositoryId === automation.repositoryId) : undefined;
			if (repository) {
				dom.append(details, dom.$('span', undefined, repository.fullName));
			}
			const triggers = automation.triggers.length
				? automation.triggers.map(describeCloudProjectTrigger).join('; ')
				: localize('cloudProjects.automations.noTriggers', "No triggers");
			dom.append(details, dom.$('span', undefined, triggers));
			if (isCloudProjectAutomationCreatedBy(automation, this._currentUserId)) {
				dom.append(details, dom.$('span', undefined, localize('cloudProjects.automations.createdByYou', "Created by You")));
			}
			const lastRun = automation.lastRun;
			const lastRunAt = lastRun?.updatedAt ?? lastRun?.createdAt;
			const lastRunTime = relativeTime(lastRunAt);
			if (automation.activeRuns.running > 0 || !automation.activeRuns.complete) {
				dom.append(details, dom.$('span', undefined, automation.activeRuns.complete
					? localize('cloudProjects.automations.activeRuns', "{0} running", automation.activeRuns.running)
					: localize('cloudProjects.automations.activeRunsAtLeast', "At least {0} running", automation.activeRuns.running)));
			}
			const lastRunElement = dom.append(details, dom.$('span', undefined, lastRun
				? lastRunTime
					? localize('cloudProjects.automations.lastRun', "Last run: {0}, {1}", describeRunStatus(lastRun.state, lastRun.outcome), lastRunTime)
					: localize('cloudProjects.automations.lastRunNoTime', "Last run: {0}", describeRunStatus(lastRun.state, lastRun.outcome))
				: localize('cloudProjects.automations.lastRunNever', "Last run: never")));
			// The same relative time as the overview; the exact date is the tooltip.
			if (lastRunTime) {
				lastRunElement.title = formatTime(lastRunAt) ?? '';
			}
			const history = this._model.getHistory(automation);
			const nextRun = history?.kind === 'ready' && automation.enabled ? formatTime(history.details?.scheduleStartsAt) : undefined;
			if (nextRun) {
				dom.append(details, dom.$('span', undefined, localize('cloudProjects.automations.nextRun', "Next run: {0}", nextRun)));
			}
			if (history?.kind === 'ready' && history.details?.pausedBy) {
				dom.append(details, dom.$('span', undefined, localize('cloudProjects.automations.pausedBy', "Paused by {0}", history.details.pausedBy)));
			}

			const actions = dom.append(item, dom.$('.automation-actions'));
			this._button(actions, localize('cloudProjects.automations.runNow', "Run Now"), `run:${key}`, () => void this._run(automation), { disabled: busy || readOnly || !executionEnabled });
			this._button(actions, automation.enabled ? localize('cloudProjects.automations.disable', "Disable") : localize('cloudProjects.automations.enable', "Enable"), `toggle:${key}`, () => void this._model.setEnabled(automation, !automation.enabled), { disabled: busy || readOnly });
			if (this._model.canAuthor) {
				this._button(actions, localize('cloudProjects.automations.edit', "Edit"), `edit:${key}`, () => void this._openForm(automation), { disabled: busy || readOnly });
			}
			const insightsOpen = this._expandedInsights.has(key);
			const revisionsOpen = this._expandedRevisions.has(key);
			const expanded = this._expandedHistory.has(key);
			this._button(actions, expanded ? localize('cloudProjects.automations.hideHistory', "Hide History") : localize('cloudProjects.automations.showHistory', "History"), `history:${key}`, () => this._toggleHistory(automation));
			const more = this._button(actions, localize('cloudProjects.automations.moreActions', "More Actions"), `more:${key}`, () => this._showMoreActions(more, automation, { busy, executionEnabled, insightsOpen, revisionsOpen }));
			more.element.setAttribute('aria-haspopup', 'menu');
			if (expanded) {
				this._renderHistory(item, automation, history);
			}
			if (insightsOpen) {
				this._renderInsights(item, automation);
			}
			if (revisionsOpen) {
				this._renderRevisions(item, automation);
			}
		}
	}

	private _showMoreActions(anchor: Button, automation: ICloudProjectAutomation, state: { readonly busy: boolean; readonly executionEnabled: boolean; readonly insightsOpen: boolean; readonly revisionsOpen: boolean }): void {
		const key = getAutomationKey(automation);
		const readOnly = this._readOnly;
		let actionRan = false;
		const act = (run: () => unknown) => () => {
			actionRan = true;
			return run();
		};
		const actions: IAction[] = [
			toAction({ id: 'runWithInstructions', label: localize('cloudProjects.automations.runWithInstructions', "Run With Instructions…"), enabled: !state.busy && !readOnly && state.executionEnabled, run: act(() => this._runWithInstructions(automation)) }),
			toAction({ id: 'insights', label: state.insightsOpen ? localize('cloudProjects.automations.hideInsights', "Hide Insights") : localize('cloudProjects.automations.showInsights', "Insights"), run: act(() => this._toggleInsights(automation)) }),
			toAction({ id: 'revisions', label: state.revisionsOpen ? localize('cloudProjects.automations.hideRevisions', "Hide Changes") : localize('cloudProjects.automations.showRevisions', "Changes"), run: act(() => this._toggleRevisions(automation)) }),
		];
		if (this._model.canManageCredentials) {
			actions.push(toAction({ id: 'credentials', label: localize('cloudProjects.automations.credentials.open', "Credentials…"), run: act(() => this._openCredentials(automation)) }));
		}
		if (this._model.canAuthor) {
			actions.push(new Separator(), toAction({ id: 'delete', label: localize('cloudProjects.automations.delete', "Delete"), enabled: !state.busy && !readOnly, run: act(() => this._delete(automation)) }));
		}
		this._contextMenuService.showContextMenu({
			getAnchor: () => anchor.element,
			getActions: () => actions,
			// An action may have opened a form or panel that has the focus now.
			onHide: () => {
				// The action may run after the menu is hidden, so the focus is checked afterwards.
				this._register(disposableTimeout(() => {
					const active = dom.getActiveElement();
					if (shouldRestoreFocusAfterMenu(actionRan, !active || active === active.ownerDocument.body)) {
						this._buttons.get(`more:${key}`)?.focus();
					}
				}, 0, this._store));
			},
		});
	}

	private _toggleInsights(automation: ICloudProjectAutomation): void {
		const key = getAutomationKey(automation);
		if (this._expandedInsights.delete(key)) {
			this._render();
			return;
		}
		this._expandedInsights.add(key);
		void this._model.loadInsights(automation);
	}

	private _toggleRevisions(automation: ICloudProjectAutomation): void {
		const key = getAutomationKey(automation);
		if (this._expandedRevisions.delete(key)) {
			this._render();
			return;
		}
		this._expandedRevisions.add(key);
		void this._model.loadRevisions(automation);
	}

	private _renderInsights(parent: HTMLElement, automation: ICloudProjectAutomation): void {
		const section = dom.append(parent, dom.$('.automation-history', { role: 'group', 'aria-label': localize('cloudProjects.automations.insights.label', "Insights for {0}", automation.name) }));
		const state = this._model.getInsights(automation);
		if (!state || state.kind === 'loading') {
			dom.append(section, dom.$('.automation-note', { role: 'status' }, localize('cloudProjects.automations.insights.loading', "Loading insights…")));
			return;
		}
		if (state.kind === 'error') {
			dom.append(section, dom.$('.automation-note.error', { role: 'alert' }, state.message));
			this._button(section, localize('cloudProjects.automations.insights.retry', "Retry"), `insights-retry:${getAutomationKey(automation)}`, () => void this._model.loadInsights(automation));
			return;
		}
		const { usage } = state;
		const format = (value: number | undefined) => value === undefined ? localize('cloudProjects.automations.insights.unknown', "Unknown")
			: usage.atLeast ? localize('cloudProjects.automations.insights.atLeast', "At least {0}", value.toLocaleString()) : value.toLocaleString();
		dom.append(section, dom.$('.automation-note', undefined, localize('cloudProjects.automations.insights.title', "Last {0} days", AUTOMATION_INSIGHTS_DAYS)));
		const list = dom.append(section, dom.$('ul', { role: 'list' }));
		const rows: [string, string][] = [
			[localize('cloudProjects.automations.insights.runs', "Runs"), format(usage.runs)],
			[localize('cloudProjects.automations.insights.input', "Input tokens"), format(usage.inputTokens)],
			[localize('cloudProjects.automations.insights.cache', "Cached input tokens"), format(usage.cacheReadTokens)],
			[localize('cloudProjects.automations.insights.output', "Output tokens"), format(usage.outputTokens)],
			[localize('cloudProjects.automations.insights.credits', "AI credits"), usage.aiCreditsNano === undefined ? format(undefined) : usage.atLeast ? localize('cloudProjects.automations.insights.atLeast', "At least {0}", (usage.aiCreditsNano / 1e9).toLocaleString(undefined, { maximumFractionDigits: 2 })) : (usage.aiCreditsNano / 1e9).toLocaleString(undefined, { maximumFractionDigits: 2 })],
		];
		for (const [label, value] of rows) {
			dom.append(list, dom.$('li.run-row', { role: 'listitem' }, `${label}: ${value}`));
		}
	}

	private _renderRevisions(parent: HTMLElement, automation: ICloudProjectAutomation): void {
		const key = getAutomationKey(automation);
		const section = dom.append(parent, dom.$('.automation-history', { role: 'group', 'aria-label': localize('cloudProjects.automations.revisions.label', "Changes to {0}", automation.name) }));
		const state = this._model.getRevisions(automation);
		if (!state || state.kind === 'loading') {
			dom.append(section, dom.$('.automation-note', { role: 'status' }, localize('cloudProjects.automations.revisions.loading', "Loading changes…")));
			return;
		}
		if (state.kind === 'error') {
			dom.append(section, dom.$('.automation-note.error', { role: 'alert' }, state.message));
			this._button(section, localize('cloudProjects.automations.revisions.retry', "Retry"), `revisions-retry:${key}`, () => void this._model.loadRevisions(automation));
			return;
		}
		if (state.partial) {
			dom.append(section, dom.$('.automation-note', undefined, localize('cloudProjects.automations.revisions.partial', "Some changes could not be read, so this list may be incomplete.")));
		}
		if (!state.revisions.length) {
			dom.append(section, dom.$('.automation-note', undefined, localize('cloudProjects.automations.revisions.empty', "No changes have been recorded.")));
		}
		const list = dom.append(section, dom.$('ul', { role: 'list' }));
		for (const revision of state.revisions) {
			const row = dom.append(list, dom.$('li.run-row', { role: 'listitem' }));
			const when = formatTime(revision.createdAt);
			dom.append(row, dom.$('span', undefined, when ?? localize('cloudProjects.automations.revisions.unknownTime', "Unknown time")));
			const kind = classifyCloudProjectRevision(revision, state.partial);
			dom.append(row, dom.$('span', undefined, kind === 'created' ? localize('cloudProjects.automations.revisions.created', "Created")
				: kind === 'changed' ? localize('cloudProjects.automations.revisions.changed', "Changed: {0}", revision.changedFields.map(describeChangeField).join(', '))
					: kind === 'tagsOnly' ? localize('cloudProjects.automations.revisions.tagsOnly', "Changed: {0}", describeChangeField('tags'))
						: localize('cloudProjects.automations.revisions.unknown', "Changes unknown")));
			const detail = state.details.get(revision.revisionId);
			if (detail === undefined || detail === 'error') {
				this._button(row, detail === 'error' ? localize('cloudProjects.automations.revisions.retryOne', "Retry") : localize('cloudProjects.automations.revisions.view', "View"), `revision:${revision.revisionId}`, () => void this._model.loadRevision(automation, revision.revisionId), { secondary: true });
			} else if (detail === 'loading') {
				dom.append(row, dom.$('span', { role: 'status' }, localize('cloudProjects.automations.revisions.loadingOne', "Loading…")));
			} else {
				dom.append(row, dom.$('pre.automation-note', undefined, detail.prompt ?? ''));
				dom.append(row, dom.$('span', undefined, localize('cloudProjects.automations.revisions.model', "Model: {0}", detail.modelId ?? localize('cloudProjects.automations.revisions.default', "Default"))));
				dom.append(row, dom.$('span', undefined, localize('cloudProjects.automations.revisions.effort', "Reasoning effort: {0}", detail.reasoningEffort ?? localize('cloudProjects.automations.revisions.default', "Default"))));
				dom.append(row, dom.$('span', undefined, detail.triggers.map(describeCloudProjectTrigger).join('; ') || localize('cloudProjects.automations.noTriggers', "No triggers")));
			}
		}
		if (state.nextCursor) {
			this._button(section, localize('cloudProjects.automations.revisions.older', "Show Older Changes"), `revisions-more:${key}`, () => void this._model.loadRevisions(automation, true), { disabled: state.loadingMore });
		}
	}

	private async _runWithInstructions(automation: ICloudProjectAutomation): Promise<void> {
		const result = await this._dialogService.input({
			message: localize('cloudProjects.automations.runWithInstructions.title', "Run \"{0}\" with extra instructions", automation.name),
			detail: localize('cloudProjects.automations.runWithInstructions.detail', "The instructions apply to this run only."),
			primaryButton: localize({ key: 'cloudProjects.automations.runWithInstructions.run', comment: ['&& denotes a mnemonic'] }, "&&Run"),
			inputs: [{ placeholder: localize('cloudProjects.automations.runWithInstructions.placeholder', "Extra instructions (optional)") }],
		});
		if (!result.confirmed) {
			return;
		}
		await this._run(automation, result.values?.[0]);
	}

	private _toggleHistory(automation: ICloudProjectAutomation): void {
		const key = getAutomationKey(automation);
		if (this._expandedHistory.delete(key)) {
			this._render();
			return;
		}
		this._expandedHistory.add(key);
		void this._model.loadHistory(automation);
	}

	private _renderHistory(parent: HTMLElement, automation: ICloudProjectAutomation, runs: CloudProjectAutomationHistoryState | undefined): void {
		const history = dom.append(parent, dom.$('.automation-history'));
		if (!runs || runs.kind === 'loading') {
			dom.append(history, dom.$('.automation-note', { role: 'status' }, localize('cloudProjects.automations.history.loading', "Loading history…")));
			return;
		}
		if (runs.kind === 'error') {
			dom.append(history, dom.$('.automation-note.error', { role: 'alert' }, runs.message));
			this._button(history, localize('cloudProjects.automations.history.retry', "Retry"), `history-retry:${getAutomationKey(automation)}`, () => void this._model.loadHistory(automation));
			return;
		}
		if (!runs.runs.length) {
			dom.append(history, dom.$('.automation-note', undefined, localize('cloudProjects.automations.history.empty', "This automation has not run yet.")));
			return;
		}
		const key = getAutomationKey(automation);
		const statuses = [...new Set(runs.runs.map(run => (run.outcome ?? run.state)))];
		const filter = this._runStatusFilter.get(key);
		if (statuses.length > 1 || filter) {
			const bar = dom.append(history, dom.$('.automation-actions', { role: 'group', 'aria-label': localize('cloudProjects.automations.history.filter', "Filter runs by status") }));
			for (const value of [undefined, ...statuses]) {
				const label = value === undefined ? localize('cloudProjects.automations.history.all', "All") : describeRunStatus(value, undefined);
				this._button(bar, label, `filter:${key}:${value ?? ''}`, () => {
					if (value === undefined) {
						this._runStatusFilter.delete(key);
					} else {
						this._runStatusFilter.set(key, value);
					}
					status(value === undefined ? localize('cloudProjects.automations.history.showingAll', "Showing all runs.") : localize('cloudProjects.automations.history.showingStatus', "Showing {0} runs.", label));
					this._render();
				}, { secondary: value !== filter, pressed: value === filter });
			}
		}
		const origins = [...new Set(runs.runs.map(run => run.origin))];
		const originFilter = this._runOriginFilter.get(key);
		if (origins.length > 1 || originFilter) {
			const bar = dom.append(history, dom.$('.automation-actions', { role: 'group', 'aria-label': localize('cloudProjects.automations.history.filterOrigin', "Filter runs by trigger") }));
			for (const value of [undefined, ...origins]) {
				const label = value === undefined ? localize('cloudProjects.automations.history.allTriggers', "All Triggers") : describeRunOrigin(value);
				this._button(bar, label, `origin:${key}:${value ?? ''}`, () => {
					if (value === undefined) {
						this._runOriginFilter.delete(key);
					} else {
						this._runOriginFilter.set(key, value);
					}
					status(value === undefined ? localize('cloudProjects.automations.history.showingAllTriggers', "Showing runs from all triggers.") : localize('cloudProjects.automations.history.showingTrigger', "Showing runs started by {0}.", label));
					this._render();
				}, { secondary: value !== originFilter, pressed: value === originFilter });
			}
		}
		const shown = runs.runs.filter(run => (!filter || ((run.outcome ?? run.state)) === filter) && (!originFilter || run.origin === originFilter));
		if (!shown.length) {
			dom.append(history, dom.$('.automation-note', { role: 'status' }, localize('cloudProjects.automations.history.noMatch', "No loaded runs match this filter.")));
		}
		const list = dom.append(history, dom.$('ul', { role: 'list' }));
		for (const run of shown) {
			const row = dom.append(list, dom.$('li.run-row', { role: 'listitem' }));
			dom.append(row, dom.$('span.run-status', undefined, describeRunStatus(run.state, run.outcome)));
			const started = formatTime(run.createdAt);
			if (started) {
				dom.append(row, dom.$('span', undefined, started));
			}
			const problem = describeCloudProjectRunProblem(run);
			if (problem) {
				dom.append(row, dom.$(isCloudProjectRunFailure(run) ? 'span.run-problem.error' : 'span.run-problem', undefined, problem));
			}
			if (run.item) {
				dom.append(row, dom.$('span', undefined, `${run.item.kind} #${run.item.number}`));
			}
			const sessionId = run.sessionId;
			if (sessionId) {
				this._button(row, localize('cloudProjects.automations.history.openSession', "Open Session"), `session:${run.runId}`, () => this._cloudProjectsService.requestOpenSession({ project: this._currentProject, sessionId }));
			}
			dom.append(row, dom.$('span', undefined, describeRunOrigin(run.origin)));
			if (this._model.canReadRunOutputs) {
				const expanded = this._expandedRuns.has(run.runId);
				this._button(row, expanded ? localize('cloudProjects.automations.history.hideOutputs', "Hide Outputs") : localize('cloudProjects.automations.history.showOutputs', "Outputs"), `outputs:${run.runId}`, () => {
					if (this._expandedRuns.delete(run.runId)) {
						this._render();
						return;
					}
					this._expandedRuns.add(run.runId);
					this._render();
					void this._model.loadRunOutputs(automation, run);
				}, { secondary: true });
				if (expanded) {
					this._renderRunOutputs(row, automation, run);
				}
			}
			if (canStopCloudProjectAutomationRun(run)) {
				this._button(row, localize('cloudProjects.automations.history.stop', "Stop"), `stop:${run.runId}`, () => void this._stop(automation, run), { disabled: this._readOnly || this._model.isBusy(`stop:${run.runId}`) });
			}
			if (problem) {
				setCloudProjectAccessibleText(row, `run:${run.runId}`, () => buildCloudProjectAccessibleText(automation.name, describeRunStatus(run.state, run.outcome), problem));
				// With no button in the row, the row itself takes focus so its text can be read in the accessible view.
				if (!findCloudProjectElements(row, element => element.tabIndex >= 0).length) {
					row.tabIndex = 0;
				}
			}
		}
		if (!runs.exhausted) {
			dom.append(history, dom.$('.automation-note', undefined, localize('cloudProjects.automations.history.more', "Older runs are not shown.")));
		}
	}

	private _renderRunOutputs(parent: HTMLElement, automation: ICloudProjectAutomation, run: ICloudProjectAutomationRun): void {
		const container = dom.append(parent, dom.$('.automation-run-outputs'));
		const outputs = this._model.getRunOutputs(run);
		if (!outputs || outputs.kind === 'loading') {
			dom.append(container, dom.$('.automation-note', { role: 'status' }, localize('cloudProjects.automations.outputs.loading', "Loading outputs…")));
			return;
		}
		if (outputs.kind === 'error') {
			dom.append(container, dom.$('.automation-note.error', { role: 'alert' }, outputs.message));
			this._button(container, localize('cloudProjects.automations.outputs.retry', "Retry"), `outputs-retry:${run.runId}`, () => void this._model.loadRunOutputs(automation, run));
			return;
		}
		if (!outputs.outputs.length) {
			dom.append(container, dom.$('.automation-note', undefined, localize('cloudProjects.automations.outputs.empty', "This run has no outputs.")));
			return;
		}
		const list = dom.append(container, dom.$('ul', { role: 'list' }));
		for (const output of outputs.outputs) {
			const item = dom.append(list, dom.$('li', { role: 'listitem' }));
			const label = sanitizeCloudProjectsText(getCloudProjectRunOutputLabel(output));
			const url = output.url;
			if (url) {
				const link = dom.append(item, dom.$('a', { href: '#', role: 'link' }));
				link.textContent = label;
				this._rowStore.add(dom.addDisposableListener(link, dom.EventType.CLICK, event => {
					dom.EventHelper.stop(event);
					void this._openerService.open(url, { allowCommands: false });
				}));
			} else {
				dom.append(item, dom.$('span')).textContent = label;
			}
			if (output.text) {
				dom.append(item, dom.$('.automation-note')).textContent = sanitizeCloudProjectsText(output.text);
			}
		}
		if (outputs.truncated) {
			dom.append(container, dom.$('.automation-note', undefined, localize('cloudProjects.automations.outputs.more', "More outputs exist than can be shown.")));
		}
	}

	private async _run(automation: ICloudProjectAutomation, prompt?: string): Promise<void> {
		const result = await this._model.run(automation, prompt);
		if (result.status === CloudProjectsWriteStatus.Succeeded) {
			status(localize('cloudProjects.automations.run.requested', "Run requested for {0}.", automation.name));
		}
	}

	private async _stop(automation: ICloudProjectAutomation, run: ICloudProjectAutomationRun): Promise<void> {
		const { confirmed } = await this._dialogService.confirm({
			type: 'warning',
			message: localize('cloudProjects.automations.stop.confirm', "Stop this run of \"{0}\"?", automation.name),
			primaryButton: localize({ key: 'cloudProjects.automations.stop.button', comment: ['&& denotes a mnemonic'] }, "&&Stop"),
		});
		if (!confirmed) {
			return;
		}
		const result = await this._model.stop(automation, run);
		if (result.status === CloudProjectsWriteStatus.Succeeded) {
			status(localize('cloudProjects.automations.run.stopped', "Run stopped."));
		}
	}

	private async _delete(automation: ICloudProjectAutomation): Promise<void> {
		const { confirmed } = await this._dialogService.confirm({
			type: 'warning',
			message: localize('cloudProjects.automations.delete.confirm', "Delete the automation \"{0}\"?", automation.name),
			detail: localize('cloudProjects.automations.delete.detail', "It will stop running. Its past runs stay available in their sessions."),
			primaryButton: localize({ key: 'cloudProjects.automations.delete.button', comment: ['&& denotes a mnemonic'] }, "&&Delete"),
		});
		if (!confirmed) {
			return;
		}
		const result = await this._model.delete(automation);
		if (result.status === CloudProjectsWriteStatus.Succeeded) {
			this._expandedHistory.delete(getAutomationKey(automation));
			status(localize('cloudProjects.automations.deleted', "Automation deleted."));
		}
	}
}
