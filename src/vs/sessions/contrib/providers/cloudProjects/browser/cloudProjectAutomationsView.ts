/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { status } from '../../../../../base/browser/ui/aria/aria.js';
import { Button } from '../../../../../base/browser/ui/button/button.js';
import { Disposable, DisposableStore, MutableDisposable } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { IDialogService } from '../../../../../platform/dialogs/common/dialogs.js';
import { IInstantiationService } from '../../../../../platform/instantiation/common/instantiation.js';
import { INotificationService } from '../../../../../platform/notification/common/notification.js';
import { defaultButtonStyles } from '../../../../../platform/theme/browser/defaultStyles.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import {
	CloudProjectAutomationRunsState,
	CloudProjectAutomationsModel,
	describeCloudProjectTrigger,
	getCloudProjectProposalChanges,
} from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutomationsModel.js';
import { ICloudProjectAutomationDetails, ICloudProjectAutomationInput, ICloudProjectAutomationProposal } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsDataModels.js';
import { CloudProjectCondition, getCloudProjectCondition } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsModel.js';
import { CloudProjectsWriteStatus, ICloudProjectsWriteUi } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsWriteRunner.js';
import { CloudProjectAutomationForm } from './cloudProjectAutomationForm.js';

function formatTime(value: string | undefined): string | undefined {
	if (!value) {
		return undefined;
	}
	const date = new Date(value);
	return Number.isNaN(date.getTime()) ? undefined : date.toLocaleString();
}

/** Runs come back from the service as free text, so only statuses the view knows get a translated name. */
function describeRunStatus(value: string | undefined): string {
	switch (value) {
		case undefined:
		case '':
			return localize('cloudProjects.automations.run.never', "Never run");
		case 'succeeded':
		case 'completed':
			return localize('cloudProjects.automations.run.succeeded', "Succeeded");
		case 'failed':
		case 'error':
			return localize('cloudProjects.automations.run.failed', "Failed");
		case 'running':
		case 'started':
		case 'queued':
			return localize('cloudProjects.automations.run.running', "Running");
		case 'cancelled':
		case 'canceled':
			return localize('cloudProjects.automations.run.cancelled', "Cancelled");
		default:
			return value;
	}
}

function describeChangeField(field: string): string {
	switch (field) {
		case 'name': return localize('cloudProjects.automations.field.name', "Name");
		case 'triggers':
		case 'schedule': return localize('cloudProjects.automations.field.schedule', "Schedule");
		case 'prompt': return localize('cloudProjects.automations.field.prompt', "Instructions");
		case 'automation': return localize('cloudProjects.automations.field.automation', "Automation");
		default: return field;
	}
}

/** The Automations of one project: the list, proposals from the coordinator, run history and the form. */
export class CloudProjectAutomationsView extends Disposable {

	private readonly _model: CloudProjectAutomationsModel;
	private readonly _list: HTMLElement;
	private readonly _formContainer: HTMLElement;
	private readonly _newButton: Button;
	private readonly _rowStore = this._register(new DisposableStore());
	private readonly _form = this._register(new MutableDisposable<CloudProjectAutomationForm>());
	private readonly _buttons = new Map<string, Button>();
	private readonly _expandedHistory = new Set<string>();
	private readonly _expandedChanges = new Set<string>();
	private _editing: { readonly automation: ICloudProjectAutomationDetails | undefined } | undefined;

	constructor(
		container: HTMLElement,
		private readonly _project: ICloudProject,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IDialogService private readonly _dialogService: IDialogService,
		@INotificationService private readonly _notificationService: INotificationService,
		@IInstantiationService private readonly _instantiationService: IInstantiationService,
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
		this._model = this._register(new CloudProjectAutomationsModel(_project.projectId, this._cloudProjectsService.data, ui));

		const root = dom.append(container, dom.$('.cloud-project-automations'));
		const header = dom.append(root, dom.$('.automations-header'));
		dom.append(header, dom.$('h1.automations-title', undefined, localize('cloudProjects.automations.title', "Automations")));
		dom.append(header, dom.$('.automations-project', undefined, _project.name));
		const headerActions = dom.append(header, dom.$('.automations-header-actions'));
		this._newButton = this._register(new Button(headerActions, { ...defaultButtonStyles }));
		this._newButton.label = localize('cloudProjects.automations.new', "New Automation");
		this._register(this._newButton.onDidClick(() => this._openForm(undefined)));
		const refresh = this._register(new Button(headerActions, { ...defaultButtonStyles, secondary: true }));
		refresh.label = localize('cloudProjects.automations.refresh', "Refresh");
		this._register(refresh.onDidClick(() => void this._model.refresh({ showLoading: true })));

		this._list = dom.append(root, dom.$('.automations-list-container'));
		this._formContainer = dom.append(root, dom.$('.automations-form-container'));
		this._formContainer.style.display = 'none';

		this._register(this._model.onDidChange(() => this._render()));
		this._register(this._cloudProjectsService.model.onDidChange(() => this._render()));
		this._render();
		void this._model.refresh({ showLoading: true });
	}

	focus(): void {
		if (this._form.value) {
			this._form.value.focus();
		} else {
			this._buttons.values().next().value?.focus();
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

	private _openForm(automation: ICloudProjectAutomationDetails | undefined): void {
		if (this._readOnly) {
			return;
		}
		this._editing = { automation };
		this._formContainer.style.display = '';
		this._list.style.display = 'none';
		dom.clearNode(this._formContainer);
		this._form.value = this._instantiationService.createInstance(CloudProjectAutomationForm, this._formContainer, this._currentProject, automation, {
			save: async (input: ICloudProjectAutomationInput) => {
				const result = await this._model.save(input, automation);
				if (result.status === CloudProjectsWriteStatus.Succeeded) {
					status(localize('cloudProjects.automations.saved', "Automation saved."));
					this._closeForm();
					return true;
				}
				return false;
			},
			cancel: () => this._closeForm(),
		});
		this._form.value.focus();
		this._render();
	}

	private _closeForm(): void {
		this._editing = undefined;
		this._form.clear();
		dom.clearNode(this._formContainer);
		this._formContainer.style.display = 'none';
		this._list.style.display = '';
		this._render();
		this.focus();
	}

	private _render(): void {
		const readOnly = this._readOnly;
		this._newButton.enabled = !readOnly && !this._editing;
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
				if (state.proposalsUnavailable) {
					this._message(localize('cloudProjects.automations.proposalsUnavailable', "Proposals could not be loaded. Refresh to try again."));
				}
				if (state.proposals.length) {
					this._renderProposals(state.proposals, state.automations);
				}
				if (!state.automations.length) {
					this._message(localize('cloudProjects.automations.empty', "This project has no automations yet. Create one to run work on a schedule."), 'empty');
				} else {
					this._renderAutomations(state.automations);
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

	private _button(parent: HTMLElement, label: string, key: string, onClick: () => void, options: { readonly disabled?: boolean; readonly secondary?: boolean } = {}): Button {
		const button = this._rowStore.add(new Button(parent, { ...defaultButtonStyles, secondary: options.secondary ?? true, small: true }));
		button.label = label;
		button.enabled = !options.disabled;
		this._buttons.set(key, button);
		this._rowStore.add(button.onDidClick(onClick));
		return button;
	}

	private _renderProposals(proposals: readonly ICloudProjectAutomationProposal[], automations: readonly ICloudProjectAutomationDetails[]): void {
		const section = dom.append(this._list, dom.$('section.automations-section'));
		dom.append(section, dom.$('h2', undefined, localize('cloudProjects.automations.proposals', "Proposed Changes")));
		const list = dom.append(section, dom.$('ul.automations-items', { role: 'list' }));
		for (const proposal of proposals) {
			const item = dom.append(list, dom.$('li.automation-item.proposal', { role: 'listitem' }));
			const line = dom.append(item, dom.$('.automation-line'));
			dom.append(line, dom.$('span.automation-name', undefined, proposal.name));
			dom.append(line, dom.$('span.automation-badge', undefined, proposal.kind === 'create'
				? localize('cloudProjects.automations.proposal.create', "New")
				: proposal.kind === 'delete'
					? localize('cloudProjects.automations.proposal.delete', "Remove")
					: localize('cloudProjects.automations.proposal.update', "Change")));
			const actions = dom.append(line, dom.$('.automation-actions'));
			const busy = this._model.isBusy(proposal.proposalId);
			const expanded = this._expandedChanges.has(proposal.proposalId);
			this._button(actions, expanded ? localize('cloudProjects.automations.proposal.hideChanges', "Hide Changes") : localize('cloudProjects.automations.proposal.viewChanges', "View Changes"), `changes:${proposal.proposalId}`, () => {
				if (!this._expandedChanges.delete(proposal.proposalId)) {
					this._expandedChanges.add(proposal.proposalId);
				}
				this._render();
			});
			this._button(actions, localize('cloudProjects.automations.proposal.apply', "Apply"), `apply:${proposal.proposalId}`, () => void this._resolveProposal(proposal, true), { disabled: busy || this._readOnly, secondary: false });
			this._button(actions, localize('cloudProjects.automations.proposal.dismiss', "Dismiss"), `dismiss:${proposal.proposalId}`, () => void this._resolveProposal(proposal, false), { disabled: busy || this._readOnly });
			if (proposal.requiresPerson) {
				dom.append(item, dom.$('.automation-note', undefined, localize('cloudProjects.automations.proposal.personOnly', "Only a person can decide this proposal. The service may refuse it here.")));
			}
			if (expanded) {
				this._renderChanges(item, proposal, automations);
			}
		}
	}

	private _renderChanges(parent: HTMLElement, proposal: ICloudProjectAutomationProposal, automations: readonly ICloudProjectAutomationDetails[]): void {
		const changes = getCloudProjectProposalChanges(proposal, automations);
		const table = dom.append(parent, dom.$('table.automation-changes'));
		const head = dom.append(dom.append(table, dom.$('thead')), dom.$('tr'));
		for (const label of [localize('cloudProjects.automations.changes.field', "Field"), localize('cloudProjects.automations.changes.before', "Before"), localize('cloudProjects.automations.changes.after', "After")]) {
			dom.append(head, dom.$('th', { scope: 'col' }, label));
		}
		const body = dom.append(table, dom.$('tbody'));
		if (!changes.length) {
			const row = dom.append(body, dom.$('tr'));
			dom.append(row, dom.$('td', { colspan: '3' }, localize('cloudProjects.automations.changes.none', "No changes to show.")));
		}
		for (const change of changes) {
			const row = dom.append(body, dom.$('tr'));
			dom.append(row, dom.$('th', { scope: 'row' }, describeChangeField(change.field)));
			dom.append(row, dom.$('td.before', undefined, change.before ?? localize('cloudProjects.automations.changes.empty', "(none)")));
			dom.append(row, dom.$('td.after', undefined, change.after ?? localize('cloudProjects.automations.changes.empty', "(none)")));
		}
	}

	private async _resolveProposal(proposal: ICloudProjectAutomationProposal, accept: boolean): Promise<void> {
		const result = await this._model.resolveProposal(proposal, accept);
		if (result.status === CloudProjectsWriteStatus.Succeeded) {
			status(accept ? localize('cloudProjects.automations.proposal.applied', "Proposal applied.") : localize('cloudProjects.automations.proposal.dismissed', "Proposal dismissed."));
		}
	}

	private _renderAutomations(automations: readonly ICloudProjectAutomationDetails[]): void {
		const section = dom.append(this._list, dom.$('section.automations-section'));
		const list = dom.append(section, dom.$('ul.automations-items', { role: 'list' }));
		const readOnly = this._readOnly;
		for (const automation of automations) {
			const id = automation.automationId;
			const busy = this._model.isBusy(id);
			const item = dom.append(list, dom.$('li.automation-item', { role: 'listitem' }));
			const line = dom.append(item, dom.$('.automation-line'));
			dom.append(line, dom.$('span.automation-name', undefined, automation.name));
			dom.append(line, dom.$(`span.automation-badge${automation.enabled ? '.enabled' : '.disabled'}`, undefined, automation.enabled
				? localize('cloudProjects.automations.enabled', "Enabled")
				: localize('cloudProjects.automations.disabled', "Disabled")));

			const details = dom.append(item, dom.$('.automation-details'));
			const triggers = automation.triggers.length
				? automation.triggers.map(describeCloudProjectTrigger).join('; ')
				: localize('cloudProjects.automations.noTriggers', "No triggers");
			dom.append(details, dom.$('span', undefined, triggers));
			const lastRun = formatTime(automation.lastRunAt);
			dom.append(details, dom.$('span', undefined, lastRun
				? localize('cloudProjects.automations.lastRun', "Last run: {0}, {1}", describeRunStatus(automation.lastRunStatus), lastRun)
				: localize('cloudProjects.automations.lastRunNever', "Last run: never")));
			const nextRun = formatTime(automation.nextRunAt);
			if (nextRun && automation.enabled) {
				dom.append(details, dom.$('span', undefined, localize('cloudProjects.automations.nextRun', "Next run: {0}", nextRun)));
			}

			const actions = dom.append(item, dom.$('.automation-actions'));
			this._button(actions, localize('cloudProjects.automations.runNow', "Run Now"), `run:${id}`, () => void this._run(automation), { disabled: busy || readOnly });
			this._button(actions, automation.enabled ? localize('cloudProjects.automations.disable', "Disable") : localize('cloudProjects.automations.enable', "Enable"), `toggle:${id}`, () => void this._model.setEnabled(automation, !automation.enabled), { disabled: busy || readOnly });
			this._button(actions, localize('cloudProjects.automations.edit', "Edit"), `edit:${id}`, () => this._openForm(automation), { disabled: busy || readOnly });
			this._button(actions, localize('cloudProjects.automations.delete', "Delete"), `delete:${id}`, () => void this._delete(automation), { disabled: busy || readOnly });
			const expanded = this._expandedHistory.has(id);
			this._button(actions, expanded ? localize('cloudProjects.automations.hideHistory', "Hide History") : localize('cloudProjects.automations.showHistory', "History"), `history:${id}`, () => this._toggleHistory(id));
			if (expanded) {
				this._renderHistory(item, id, this._model.getRuns(id));
			}
		}
	}

	private _toggleHistory(automationId: string): void {
		if (this._expandedHistory.delete(automationId)) {
			this._render();
			return;
		}
		this._expandedHistory.add(automationId);
		void this._model.loadRuns(automationId);
	}

	private _renderHistory(parent: HTMLElement, automationId: string, runs: CloudProjectAutomationRunsState | undefined): void {
		const history = dom.append(parent, dom.$('.automation-history'));
		if (!runs || runs.kind === 'loading') {
			dom.append(history, dom.$('.automation-note', { role: 'status' }, localize('cloudProjects.automations.history.loading', "Loading history…")));
			return;
		}
		if (runs.kind === 'error') {
			dom.append(history, dom.$('.automation-note.error', { role: 'alert' }, runs.message));
			this._button(history, localize('cloudProjects.automations.history.retry', "Retry"), `history-retry:${automationId}`, () => void this._model.loadRuns(automationId));
			return;
		}
		if (!runs.runs.length) {
			dom.append(history, dom.$('.automation-note', undefined, localize('cloudProjects.automations.history.empty', "This automation has not run yet.")));
			return;
		}
		const list = dom.append(history, dom.$('ul', { role: 'list' }));
		for (const run of runs.runs) {
			const row = dom.append(list, dom.$('li.run-row', { role: 'listitem' }));
			dom.append(row, dom.$('span.run-status', undefined, describeRunStatus(run.status)));
			const started = formatTime(run.startedAt);
			if (started) {
				dom.append(row, dom.$('span', undefined, started));
			}
			const finished = formatTime(run.finishedAt);
			if (finished) {
				dom.append(row, dom.$('span', undefined, localize('cloudProjects.automations.history.finished', "Finished {0}", finished)));
			}
			const sessionId = run.sessionId;
			if (sessionId) {
				this._button(row, localize('cloudProjects.automations.history.openSession', "Open Session"), `session:${run.runId}`, () => this._cloudProjectsService.requestOpenSession({ project: this._currentProject, sessionId }));
			}
		}
	}

	private async _run(automation: ICloudProjectAutomationDetails): Promise<void> {
		const result = await this._model.run(automation);
		if (result.status === CloudProjectsWriteStatus.Succeeded) {
			status(localize('cloudProjects.automations.run.requested', "Run requested for {0}.", automation.name));
		}
	}

	private async _delete(automation: ICloudProjectAutomationDetails): Promise<void> {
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
			this._expandedHistory.delete(automation.automationId);
			status(localize('cloudProjects.automations.deleted', "Automation deleted."));
		}
	}
}
