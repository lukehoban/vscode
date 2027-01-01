/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { Button } from '../../../../../base/browser/ui/button/button.js';
import { InputBox } from '../../../../../base/browser/ui/inputbox/inputBox.js';
import { Checkbox } from '../../../../../base/browser/ui/toggle/toggle.js';
import { RunOnceScheduler } from '../../../../../base/common/async.js';
import { Disposable, DisposableStore, toDisposable } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { IContextViewService } from '../../../../../platform/contextview/browser/contextView.js';
import { defaultButtonStyles, defaultCheckboxStyles, defaultInputBoxStyles } from '../../../../../platform/theme/browser/defaultStyles.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { CloudProjectAutomationTrigger, ICloudProjectAutomation, ICloudProjectAutomationInput, ICloudProjectAutomationModelOption, ICloudProjectAutomationOriginal, ICloudProjectTriggerCatalogEntry, ICloudProjectTriggerValidation, withCloudProjectScheduleCron } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutomationsTypes.js';
import { sanitizeCloudProjectsText } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsDataModels.js';
import { buildCloudProjectConclusionsFilter, formatCloudProjectItemLabelGroups, parseCloudProjectItemLabelsText, readCloudProjectItemLabelGroups, supportsCloudProjectItemLabels, withCloudProjectItemLabels, describeCloudProjectCron, describeCloudProjectTrigger, validateCloudProjectAutomationInput, validateCloudProjectCron } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutomationsModel.js';
import { appendSelect } from './cloudProjectViewUtils.js';

const keepModel = '\u0000keep';

interface IScheduleRow {
	readonly element: HTMLElement;
	readonly input: InputBox;
	readonly hint: HTMLElement;
	/** The trigger as it was read, so one that is not changed is sent back as it came. */
	readonly trigger?: CloudProjectAutomationTrigger;
}

export interface ICloudProjectAutomationFormCallbacks {
	/** Resolves `true` when the automation was saved, which closes the form. */
	save(input: ICloudProjectAutomationInput): Promise<boolean>;
	/** Checks triggers with the service. Absent when only the local check is possible. */
	validateTriggers?(repositoryId: string, triggers: readonly CloudProjectAutomationTrigger[]): Promise<ICloudProjectTriggerValidation>;
	/** The models to choose from; the model section is left out when this is absent or empty. */
	getModels?(): Promise<readonly ICloudProjectAutomationModelOption[]>;
	/** The events that can start an automation; the event picker is left out when this is absent or empty. */
	getTriggerCatalog?(): Promise<readonly ICloudProjectTriggerCatalogEntry[]>;
	cancel(): void;
}

/** What was typed into the form, for bringing it back when it is opened again. It holds no credentials: those are not part of this form. */
export interface ICloudProjectAutomationFormDraft {
	readonly name: string;
	readonly prompt: string;
	readonly schedules: readonly string[];
	readonly eventTriggers: readonly CloudProjectAutomationTrigger[];
	readonly otherTriggers: readonly CloudProjectAutomationTrigger[];
	readonly repositoryId: string;
	readonly enabled: boolean;
	/** The chosen model, or `undefined` when none was chosen. */
	readonly modelId: string | undefined;
	readonly reasoningEffort: string | undefined;
}

/** The form to create or edit one automation. Everything it shows is set as text, never as markup. */
export class CloudProjectAutomationForm extends Disposable {

	private readonly _name: InputBox;
	private readonly _nameError: HTMLElement;
	private readonly _prompt: InputBox;
	private readonly _promptError: HTMLElement;
	private readonly _schedules: IScheduleRow[] = [];
	private readonly _schedulesContainer: HTMLElement;
	private readonly _repository: HTMLSelectElement | undefined;
	private readonly _enabled: Checkbox;
	private readonly _saveButton: Button;
	private readonly _rowStore = this._register(new DisposableStore());
	private _eventTriggers: CloudProjectAutomationTrigger[];
	/** Triggers this client cannot read. They are shown, can be removed, and are otherwise sent back unchanged. */
	private _otherTriggers: CloudProjectAutomationTrigger[];
	private readonly _currentEffort: string | undefined;
	private readonly _eventsContainer: HTMLElement;
	private readonly _eventsStore = this._register(new DisposableStore());
	private readonly _modelSection: HTMLElement;
	private readonly _currentModelId: string | undefined;
	private _modelSelect: HTMLSelectElement | undefined;
	private _effortSelect: HTMLSelectElement | undefined;
	private readonly _triggerPreview: HTMLElement;
	private readonly _previewScheduler = this._register(new RunOnceScheduler(() => void this._updatePreview(), 500));
	private _previewVersion = 0;
	private _saving = false;

	readonly element: HTMLElement;

	constructor(
		container: HTMLElement,
		project: ICloudProject,
		_automation: ICloudProjectAutomation | undefined,
		original: ICloudProjectAutomationOriginal | undefined,
		private readonly _callbacks: ICloudProjectAutomationFormCallbacks,
		private readonly _draft: ICloudProjectAutomationFormDraft | undefined,
		@IContextViewService private readonly _contextViewService: IContextViewService,
	) {
		super();
		this._eventTriggers = [...(_draft?.eventTriggers ?? _automation?.triggers.filter(trigger => trigger.kind === 'event') ?? [])];
		this._otherTriggers = [...(_draft?.otherTriggers ?? _automation?.triggers.filter(trigger => trigger.kind === 'other') ?? [])];
		this._currentModelId = original?.modelId ?? _automation?.modelId;
		this._currentEffort = original?.reasoningEffort;

		this.element = dom.append(container, dom.$('form.cloud-project-automation-form', { novalidate: '' }));
		this._register(dom.addDisposableListener(this.element, dom.EventType.SUBMIT, event => {
			event.preventDefault();
			void this._submit();
		}));

		dom.append(this.element, dom.$('h2.form-title', undefined, _automation
			? localize('cloudProjects.automations.form.editTitle', "Edit Automation")
			: localize('cloudProjects.automations.form.createTitle', "New Automation")));

		const nameLabel = this._field(localize('cloudProjects.automations.form.name', "Name"));
		this._name = this._register(new InputBox(nameLabel.field, this._contextViewService, {
			ariaLabel: localize('cloudProjects.automations.form.name', "Name"),
			inputBoxStyles: defaultInputBoxStyles,
		}));
		this._name.value = _draft?.name ?? _automation?.name ?? '';
		this._nameError = nameLabel.error;

		const promptLabel = this._field(localize('cloudProjects.automations.form.prompt', "Instructions"));
		this._prompt = this._register(new InputBox(promptLabel.field, this._contextViewService, {
			ariaLabel: localize('cloudProjects.automations.form.prompt', "Instructions"),
			placeholder: localize('cloudProjects.automations.form.promptPlaceholder', "Describe what the automation should do each time it runs"),
			flexibleHeight: true,
			flexibleMaxHeight: 240,
			inputBoxStyles: defaultInputBoxStyles,
		}));
		this._prompt.value = _draft?.prompt ?? original?.prompt ?? '';
		this._promptError = promptLabel.error;

		const schedulesSection = dom.append(this.element, dom.$('.form-section'));
		dom.append(schedulesSection, dom.$('.form-label', undefined, localize('cloudProjects.automations.form.schedules', "Schedules")));
		this._schedulesContainer = dom.append(schedulesSection, dom.$('.schedules'));
		if (_draft) {
			for (const cron of _draft.schedules) {
				this._addSchedule(cron, false, _automation?.triggers.find(trigger => trigger.kind === 'schedule' && trigger.cron === cron));
			}
		} else {
			for (const trigger of _automation?.triggers ?? []) {
				if (trigger.kind === 'schedule') {
					this._addSchedule(trigger.cron, false, trigger);
				}
			}
		}
		this._triggerPreview = dom.append(schedulesSection, dom.$('.form-hint', { 'aria-live': 'polite' }));
		const addSchedule = this._register(new Button(schedulesSection, { ...defaultButtonStyles, secondary: true }));
		addSchedule.label = localize('cloudProjects.automations.form.addSchedule', "Add Schedule");
		this._register(addSchedule.onDidClick(() => this._addSchedule('', true)));

		const events = dom.append(this.element, dom.$('.form-section'));
		dom.append(events, dom.$('.form-label', undefined, localize('cloudProjects.automations.form.events', "Event Triggers")));
		this._eventsContainer = dom.append(events, dom.$('ul.event-triggers'));
		this._renderEvents();
		if (this._callbacks.getTriggerCatalog) {
			void this._callbacks.getTriggerCatalog().then(catalog => {
				if (!this._store.isDisposed && catalog.length) {
					this._addEventPicker(events, catalog);
				}
			}, () => undefined);
		}

		const repositories = project.repositories.repositories;
		const repositorySection = dom.append(this.element, dom.$('.form-section'));
		const repositoryLabel = dom.append(repositorySection, dom.$('label.form-label', undefined, localize('cloudProjects.automations.form.repository', "Repository")));
		const { select: repository } = appendSelect(repositorySection);
		repositoryLabel.setAttribute('for', 'cloud-project-automation-repository'); repository.id = 'cloud-project-automation-repository';
		for (const entry of repositories) {
			dom.append(repository, dom.$<HTMLOptionElement>('option', { value: entry.repositoryId }, entry.fullName));
		}
		repository.value = _automation?.repositoryId ?? (_draft && repositories.some(entry => entry.repositoryId === _draft.repositoryId) ? _draft.repositoryId : repositories[0]?.repositoryId) ?? '';
		repository.disabled = !!_automation;
		this._repository = repository;

		this._enabled = this._register(new Checkbox(localize('cloudProjects.automations.form.enabled', "Enabled"), _automation?.enabled ?? _draft?.enabled ?? true, defaultCheckboxStyles));
		if (!_automation) {
			const enabledRow = dom.append(this.element, dom.$('.form-section.checkbox-row'));
			enabledRow.appendChild(this._enabled.domNode);
			dom.append(enabledRow, dom.$('span.checkbox-label', undefined, localize('cloudProjects.automations.form.enabled', "Enabled")));
		}
		this._schedulePreview();

		this._modelSection = dom.append(this.element, dom.$('.form-section'));
		this._modelSection.style.display = 'none';
		if (this._callbacks.getModels) {
			void this._callbacks.getModels().then(models => {
				if (!this._store.isDisposed && models.length) {
					this._renderModels(models, !!_automation);
				}
			}, () => undefined);
		}

		const actions = dom.append(this.element, dom.$('.form-actions'));
		this._saveButton = this._register(new Button(actions, { ...defaultButtonStyles }));
		this._saveButton.label = localize('cloudProjects.automations.form.save', "Save");
		this._register(this._saveButton.onDidClick(() => void this._submit()));
		const cancel = this._register(new Button(actions, { ...defaultButtonStyles, secondary: true }));
		cancel.label = localize('cloudProjects.automations.form.cancel', "Cancel");
		this._register(cancel.onDidClick(() => this._callbacks.cancel()));
	}

	focus(): void {
		this._name.focus();
	}

	/** What was typed so far. Triggers are as they are in the form; nothing is validated. */
	getDraft(): ICloudProjectAutomationFormDraft {
		const modelValue = this._modelSelect?.value;
		const modelChosen = modelValue !== undefined && modelValue !== keepModel;
		return {
			name: this._name.value,
			prompt: this._prompt.value,
			schedules: this._schedules.map(row => row.input.value),
			eventTriggers: this._eventTriggers,
			otherTriggers: this._otherTriggers,
			repositoryId: this._repository?.value ?? '',
			enabled: this._enabled.checked,
			modelId: this._modelSelect ? (modelChosen ? modelValue : undefined) : this._draft?.modelId,
			reasoningEffort: this._modelSelect ? (modelChosen ? this._effortSelect?.value || undefined : undefined) : this._draft?.reasoningEffort,
		};
	}

	private _field(label: string): { readonly field: HTMLElement; readonly error: HTMLElement } {
		const section = dom.append(this.element, dom.$('.form-section'));
		dom.append(section, dom.$('.form-label', undefined, label));
		const field = dom.append(section, dom.$('.form-field'));
		const error = dom.append(section, dom.$('.form-error', { role: 'alert' }));
		return { field, error };
	}

	private _addSchedule(cron: string, focus = false, trigger?: CloudProjectAutomationTrigger): void {
		const store = this._rowStore.add(new DisposableStore());
		const element = dom.append(this._schedulesContainer, dom.$('.schedule-row'));
		const line = dom.append(element, dom.$('.schedule-line'));
		const input = store.add(new InputBox(line, this._contextViewService, {
			ariaLabel: localize('cloudProjects.automations.form.cron', "Cron expression"),
			placeholder: localize('cloudProjects.automations.form.cronPlaceholder', "Minute Hour Day Month Weekday, for example 0 9 * * 1"),
			inputBoxStyles: defaultInputBoxStyles,
		}));
		input.value = cron;
		const hint = dom.append(element, dom.$('.form-hint', { 'aria-live': 'polite' }));
		const row: IScheduleRow = { element, input, hint, trigger };
		const remove = store.add(new Button(line, { ...defaultButtonStyles, secondary: true }));
		remove.label = localize('cloudProjects.automations.form.removeSchedule', "Remove");
		store.add(remove.onDidClick(() => {
			this._schedules.splice(this._schedules.indexOf(row), 1);
			element.remove();
			this._rowStore.delete(store);
			this._schedulePreview();
		}));
		store.add(input.onDidChange(() => {
			this._updateScheduleHint(row);
			this._schedulePreview();
		}));
		this._schedules.push(row);
		this._updateScheduleHint(row);
		if (focus) {
			input.focus();
		}
	}

	private _updateScheduleHint(row: IScheduleRow, showEmpty = false): void {
		if (this._callbacks.validateTriggers) {
			return;
		}
		const value = row.input.value;
		const error = value.trim() || showEmpty ? validateCloudProjectCron(value) : undefined;
		row.hint.classList.toggle('form-error', !!error);
		row.hint.textContent = error ?? (value.trim() ? describeCloudProjectCron(value) : '');
		row.input.inputElement.setAttribute('aria-invalid', error ? 'true' : 'false');
	}

	private _itemLabelErrorCount = 0;
	private readonly _itemLabelEditors: { readonly input: InputBox; error: string | undefined }[] = [];

	private _renderEvents(): void {
		this._eventsStore.clear();
		dom.clearNode(this._eventsContainer);
		for (const initial of [...this._eventTriggers, ...this._otherTriggers]) {
			const row = { trigger: initial };
			const trigger = initial;
			const item = dom.append(this._eventsContainer, dom.$('li'));
			dom.append(item, dom.$('span', undefined, trigger.kind === 'event' ? describeCloudProjectTrigger(trigger) : localize('cloudProjects.automations.form.otherTrigger', "Other trigger")));
			if (trigger.kind === 'event' && supportsCloudProjectItemLabels(trigger.event)) {
				this._renderItemLabelsEditor(item, row as { trigger: CloudProjectAutomationTrigger & { readonly kind: 'event' } });
			}
			const remove = this._eventsStore.add(new Button(item, { ...defaultButtonStyles, secondary: true }));
			remove.label = localize('cloudProjects.automations.form.removeEvent', "Remove");
			this._eventsStore.add(remove.onDidClick(() => {
				this._eventTriggers = this._eventTriggers.filter(candidate => candidate !== row.trigger);
				this._otherTriggers = this._otherTriggers.filter(candidate => candidate !== row.trigger);
				this._renderEvents();
				this._schedulePreview();
			}));
		}
	}

	private _itemLabelsLabel(): string {
		return localize('cloudProjects.automations.form.itemLabels', "Item labels: separate labels with commas and groups with semicolons; start a label with ! to require its absence");
	}

	/** Edits only `itemLabels`. A value the text form cannot hold is shown but not editable, and is sent back unchanged. */
	private _renderItemLabelsEditor(item: HTMLElement, row: { trigger: CloudProjectAutomationTrigger & { readonly kind: 'event' } }): void {
		const stored = row.trigger.filters?.itemLabels;
		const groups = stored === undefined ? [] : readCloudProjectItemLabelGroups(stored);
		if (!groups) {
			return;
		}
		const input = this._eventsStore.add(new InputBox(item, this._contextViewService, {
			ariaLabel: this._itemLabelsLabel(),
			placeholder: localize('cloudProjects.automations.form.itemLabelsEditPlaceholder', "Item labels (optional)"),
			inputBoxStyles: defaultInputBoxStyles,
		}));
		input.value = formatCloudProjectItemLabelGroups(groups);
		const error = dom.append(item, dom.$('.form-error', { id: `item-labels-error-${this._itemLabelErrorCount++}` }));
		const entry = { input, error: undefined as string | undefined };
		this._itemLabelEditors.push(entry);
		this._eventsStore.add(toDisposable(() => this._itemLabelEditors.splice(this._itemLabelEditors.indexOf(entry), 1)));
		this._eventsStore.add(input.onDidChange(value => {
			const parsed = parseCloudProjectItemLabelsText(value);
			entry.error = parsed.error;
			error.textContent = parsed.error ?? '';
			input.inputElement.setAttribute('aria-invalid', parsed.error === undefined ? 'false' : 'true');
			if (parsed.error === undefined) {
				input.inputElement.removeAttribute('aria-describedby');
				const updated = { ...row.trigger, filters: withCloudProjectItemLabels(row.trigger.filters, parsed.groups) };
				this._eventTriggers = this._eventTriggers.map(candidate => candidate === row.trigger ? updated : candidate);
				row.trigger = updated;
				this._schedulePreview();
			} else {
				input.inputElement.setAttribute('aria-describedby', error.id);
			}
		}));
	}

	private _addEventPicker(parent: HTMLElement, catalog: readonly ICloudProjectTriggerCatalogEntry[]): void {
		const picker = dom.append(parent, dom.$('.event-picker'));
		const { select: eventSelect } = appendSelect(picker, localize('cloudProjects.automations.form.event', "Event"));
		const { select: actionSelect, field: actionField } = appendSelect(picker, localize('cloudProjects.automations.form.action', "Action"));
		const { select: mergedSelect, field: mergedField } = appendSelect(picker, localize('cloudProjects.automations.form.merged', "Merged"));
		dom.append(mergedSelect, dom.$<HTMLOptionElement>('option', { value: 'true' }, localize('cloudProjects.automations.form.mergedYes', "Merged")));
		dom.append(mergedSelect, dom.$<HTMLOptionElement>('option', { value: 'false' }, localize('cloudProjects.automations.form.mergedNo', "Closed without merging")));
		const conclusions = this._register(new InputBox(picker, this._contextViewService, {
			ariaLabel: localize('cloudProjects.automations.form.conclusions', "Conclusions, separated by commas"),
			placeholder: localize('cloudProjects.automations.form.conclusionsPlaceholder', "Conclusions, for example failure, success"),
			inputBoxStyles: defaultInputBoxStyles,
		}));
		const conclusionChoices = dom.append(picker, dom.$<HTMLSelectElement>('select', { multiple: 'true', 'aria-label': localize('cloudProjects.automations.form.conclusionChoices', "Conclusions") }));
		const conclusionsHint = dom.append(picker, dom.$('.form-hint'));
		const labels = this._register(new InputBox(picker, this._contextViewService, {
			ariaLabel: localize('cloudProjects.automations.form.labels', "Labels, separated by commas"),
			placeholder: localize('cloudProjects.automations.form.labelsPlaceholder', "Only for these labels, separated by commas (optional)"),
			inputBoxStyles: defaultInputBoxStyles,
		}));
		const itemLabels = this._register(new InputBox(picker, this._contextViewService, {
			ariaLabel: this._itemLabelsLabel(),
			placeholder: localize('cloudProjects.automations.form.itemLabelsPlaceholder', "Only for items with labels, for example bug, !wontfix; docs (optional)"),
			inputBoxStyles: defaultInputBoxStyles,
		}));
		const itemLabelsError = dom.append(picker, dom.$('.form-error', { role: 'alert' }));
		this._register(itemLabels.onDidChange(value => {
			// The labels are first checked when they are added. After that, the error follows what is typed.
			if (itemLabelsError.textContent) {
				itemLabelsError.textContent = parseCloudProjectItemLabelsText(value).error ?? '';
			}
		}));
		const { select: draftSelect, field: draftField } = appendSelect(picker, localize('cloudProjects.automations.form.draft', "Draft pull requests"));
		dom.append(draftSelect, dom.$<HTMLOptionElement>('option', { value: '' }, localize('cloudProjects.automations.form.draftAny', "Drafts and ready for review")));
		dom.append(draftSelect, dom.$<HTMLOptionElement>('option', { value: 'true' }, localize('cloudProjects.automations.form.draftOnly', "Drafts only")));
		dom.append(draftSelect, dom.$<HTMLOptionElement>('option', { value: 'false' }, localize('cloudProjects.automations.form.draftNo', "Ready for review only")));
		for (const entry of catalog) {
			dom.append(eventSelect, dom.$<HTMLOptionElement>('option', { value: entry.event }, entry.label));
		}
		const current = (): { entry: ICloudProjectTriggerCatalogEntry; action: string } => {
			const entry = catalog.find(candidate => candidate.event === eventSelect.value) ?? catalog[0];
			return { entry, action: actionSelect.value };
		};
		const refreshActions = () => {
			const { entry } = current();
			dom.clearNode(actionSelect);
			for (const action of entry.actions) {
				dom.append(actionSelect, dom.$<HTMLOptionElement>('option', { value: action }, action));
			}
			actionField.style.display = entry.actions.length ? '' : 'none';
		};
		const refreshFilters = () => {
			const { entry } = current();
			const joined = entry.actions.length ? `${entry.event}.${actionSelect.value}` : entry.event;
			mergedField.style.display = joined === 'pull_request.closed' ? '' : 'none';
			const choices = entry.conclusions.get(joined) ?? [];
			const hasChoices = choices.length > 0;
			// workflow_run.completed needs conclusions even when the catalog gives no choices.
			const needsConclusions = hasChoices || joined === 'workflow_run.completed';
			conclusions.element.style.display = needsConclusions && !hasChoices ? '' : 'none';
			// Without choices the list is only hidden, so what was chosen is still there when it is offered again.
			if (hasChoices) {
				const chosen = new Set([...conclusionChoices.selectedOptions].map(option => option.value));
				dom.clearNode(conclusionChoices);
				for (const choice of choices) {
					const option = dom.append(conclusionChoices, dom.$<HTMLOptionElement>('option', { value: choice }, sanitizeCloudProjectsText(choice, 100)));
					option.selected = chosen.has(choice);
				}
			}
			conclusionChoices.style.display = needsConclusions && hasChoices ? '' : 'none';
			const conclusionsRequired = joined === 'workflow_run.completed';
			const conclusionsText = conclusionsRequired
				? localize('cloudProjects.automations.form.conclusionsRequired', "Conclusions (required): choose at least one")
				: localize('cloudProjects.automations.form.conclusionsOptional', "Conclusions (optional): leave empty to run for any conclusion");
			conclusionsHint.textContent = conclusionsText;
			conclusionsHint.style.display = needsConclusions ? '' : 'none';
			conclusions.setAriaLabel(conclusionsText);
			conclusionChoices.setAttribute('aria-label', conclusionsText);
			labels.element.style.display = entry.event === 'issues' || entry.event === 'pull_request' ? (['labeled', 'unlabeled'].includes(actionSelect.value) ? '' : 'none') : 'none';
			draftField.style.display = entry.event === 'pull_request' ? '' : 'none';
			const itemLabelsOffered = supportsCloudProjectItemLabels(joined);
			itemLabels.element.style.display = itemLabelsOffered ? '' : 'none';
			itemLabelsError.textContent = '';
		};
		this._register(dom.addDisposableListener(eventSelect, dom.EventType.CHANGE, () => {
			refreshActions();
			refreshFilters();
		}));
		this._register(dom.addDisposableListener(actionSelect, dom.EventType.CHANGE, refreshFilters));
		refreshActions();
		refreshFilters();
		const add = this._register(new Button(picker, { ...defaultButtonStyles, secondary: true }));
		add.label = localize('cloudProjects.automations.form.addEvent', "Add Event Trigger");
		this._register(add.onDidClick(() => {
			const { entry, action } = current();
			const event = entry.actions.length ? `${entry.event}.${action}` : entry.event;
			const filters: Record<string, unknown> = {};
			if (event === 'pull_request.closed') {
				filters.merged = mergedSelect.value === 'true';
			} else if (event === 'workflow_run.completed' || (entry.conclusions.get(event)?.length ?? 0) > 0) {
				const values = conclusionChoices.style.display === 'none'
					? conclusions.value.split(',').map(value => value.trim()).filter(value => value)
					: [...conclusionChoices.selectedOptions].map(option => option.value);
				const built = buildCloudProjectConclusionsFilter(event, values);
				if (!built) {
					(conclusionChoices.style.display === 'none' ? conclusions : conclusionChoices).focus();
					return;
				}
				Object.assign(filters, built);
			}
			if (labels.element.style.display !== 'none') {
				const values = labels.value.split(',').map(value => value.trim()).filter(value => value);
				if (values.length) {
					filters.labels = values;
				}
			}
			if (itemLabels.element.style.display !== 'none') {
				const parsed = parseCloudProjectItemLabelsText(itemLabels.value);
				if (parsed.error !== undefined) {
					itemLabelsError.textContent = parsed.error;
					itemLabels.focus();
					return;
				}
				Object.assign(filters, withCloudProjectItemLabels(filters, parsed.groups));
			}
			if (draftField.style.display !== 'none' && draftSelect.value) {
				filters.draft = draftSelect.value === 'true';
			}
			this._eventTriggers = [...this._eventTriggers, { kind: 'event', event, filters }];
			this._renderEvents();
			this._schedulePreview();
		}));
	}

	private _renderModels(models: readonly ICloudProjectAutomationModelOption[], isEdit: boolean): void {
		this._modelSection.style.display = '';
		const label = dom.append(this._modelSection, dom.$('label.form-label', undefined, localize('cloudProjects.automations.form.model', "Model")));
		const pickers = dom.append(this._modelSection, dom.$('.model-pickers'));
		const { select } = appendSelect(pickers);
		select.id = 'cloud-project-automation-model';
		label.setAttribute('for', select.id);
		dom.append(select, dom.$<HTMLOptionElement>('option', { value: keepModel }, isEdit ? localize('cloudProjects.automations.form.modelKeep', "Keep current") : localize('cloudProjects.automations.form.modelDefault', "Default")));
		if (isEdit) {
			dom.append(select, dom.$<HTMLOptionElement>('option', { value: '' }, localize('cloudProjects.automations.form.modelClear', "Use the default")));
		}
		for (const model of models) {
			dom.append(select, dom.$<HTMLOptionElement>('option', { value: model.id }, model.name));
		}
		const draftModel = this._draft?.modelId;
		select.value = draftModel !== undefined && (draftModel === '' && isEdit || models.some(model => model.id === draftModel))
			? draftModel
			: this._currentModelId && models.some(model => model.id === this._currentModelId) ? this._currentModelId : keepModel;
		const { select: effort, field: effortField } = appendSelect(pickers, localize('cloudProjects.automations.form.effort', "Reasoning effort"));
		const currentEffort = this._currentEffort;
		const refreshEfforts = () => {
			const efforts = models.find(model => model.id === select.value)?.reasoningEfforts ?? [];
			dom.clearNode(effort);
			dom.append(effort, dom.$<HTMLOptionElement>('option', { value: '' }, localize('cloudProjects.automations.form.effortDefault', "Default effort")));
			for (const value of efforts) {
				dom.append(effort, dom.$<HTMLOptionElement>('option', { value }, value));
			}
			effortField.style.display = efforts.length ? '' : 'none';
			// The current effort is kept while the model supports it; otherwise it goes back to the default.
			const draftEffort = this._draft?.modelId === select.value ? this._draft.reasoningEffort : undefined;
			effort.value = draftEffort !== undefined && efforts.includes(draftEffort) ? draftEffort
				: currentEffort !== undefined && efforts.includes(currentEffort) && select.value === this._currentModelId ? currentEffort : '';
		};
		this._register(dom.addDisposableListener(select, dom.EventType.CHANGE, refreshEfforts));
		refreshEfforts();
		this._modelSelect = select;
		this._effortSelect = effort;
	}

	private _schedulePreview(): void {
		if (this._callbacks.validateTriggers) {
			this._previewScheduler.schedule();
		}
	}

	/** Asks the service about the triggers and shows when the automation would start next, or why they are not valid. */
	private async _checkTriggers(): Promise<string | undefined> {
		const validate = this._callbacks.validateTriggers;
		const input = this._collect();
		// Also when there is nothing to check, so that an answer still on its way is not shown.
		const version = ++this._previewVersion;
		if (!validate || !input.triggers.length) {
			this._triggerPreview.classList.remove('form-error');
			this._triggerPreview.textContent = '';
			return undefined;
		}
		try {
			const result = await validate(input.repositoryId, input.triggers);
			if (version === this._previewVersion) {
				this._triggerPreview.classList.remove('form-error');
				this._triggerPreview.textContent = [result.next ? localize('cloudProjects.automations.form.next', "Next run: {0}", new Date(result.next).toLocaleString()) : '', ...result.warnings].filter(Boolean).join(' ');
			}
			return undefined;
		} catch (error) {
			const message = error instanceof Error ? error.message : String(error);
			if (version === this._previewVersion) {
				this._triggerPreview.classList.add('form-error');
				this._triggerPreview.textContent = message;
			}
			return message;
		}
	}

	private async _updatePreview(): Promise<void> {
		await this._checkTriggers();
	}

	private _collect(): ICloudProjectAutomationInput {
		const triggers: CloudProjectAutomationTrigger[] = [
			...this._schedules.map((row): CloudProjectAutomationTrigger => row.trigger?.kind === 'schedule' && row.trigger.cron === row.input.value.trim() ? row.trigger : { kind: 'schedule', cron: row.input.value.trim(), raw: withCloudProjectScheduleCron(row.trigger?.raw, row.input.value.trim()) }),
			...this._eventTriggers,
			...this._otherTriggers,
		];
		// Nothing is sent for the model unless one was chosen or cleared: the service then keeps what it has.
		const modelValue = this._modelSelect?.value;
		const modelChosen = modelValue !== undefined && modelValue !== keepModel;
		return {
			modelId: modelChosen ? modelValue : undefined,
			reasoningEffort: modelChosen && modelValue ? this._effortSelect?.value || undefined : undefined,
			name: this._name.value.trim(),
			prompt: this._prompt.value.trim(),
			triggers,
			repositoryId: this._repository?.value ?? '',
			enabled: this._enabled.checked,
		};
	}

	private async _submit(): Promise<void> {
		if (this._saving) {
			return;
		}
		const input = this._collect();
		const errors = validateCloudProjectAutomationInput(input, !this._callbacks.validateTriggers);
		this._nameError.textContent = errors.name ?? '';
		if (errors.triggers) {
			this._triggerPreview.classList.add('form-error');
			this._triggerPreview.textContent = errors.triggers;
		}
		this._promptError.textContent = errors.prompt ?? errors.record ?? '';
		this._schedules.forEach(row => this._updateScheduleHint(row, true));
		const invalidItemLabels = this._itemLabelEditors.find(editor => editor.error !== undefined);
		if (invalidItemLabels) {
			invalidItemLabels.input.focus();
			return;
		}
		if (errors.hasErrors) {
			const firstInvalid = errors.name ? this._name : errors.prompt ? this._prompt : this._schedules.find((_, index) => errors.cron[index] !== undefined)?.input;
			firstInvalid?.focus();
			return;
		}
		this._saving = true;
		this._saveButton.enabled = false;
		try {
			if (await this._checkTriggers()) {
				return;
			}
			await this._callbacks.save(input);
		} finally {
			this._saving = false;
			this._saveButton.enabled = true;
		}
	}
}
