/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { Button } from '../../../../../base/browser/ui/button/button.js';
import { InputBox } from '../../../../../base/browser/ui/inputbox/inputBox.js';
import { Checkbox } from '../../../../../base/browser/ui/toggle/toggle.js';
import { Disposable, DisposableStore } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { IContextViewService } from '../../../../../platform/contextview/browser/contextView.js';
import { defaultButtonStyles, defaultCheckboxStyles, defaultInputBoxStyles } from '../../../../../platform/theme/browser/defaultStyles.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { CloudProjectAutomationTrigger, ICloudProjectAutomationDetails, ICloudProjectAutomationInput } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsDataModels.js';
import { describeCloudProjectCron, MAX_AUTOMATION_NAME_LENGTH, MAX_AUTOMATION_PROMPT_LENGTH, validateCloudProjectAutomationInput, validateCloudProjectCron } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutomationsModel.js';

interface IScheduleRow {
	readonly element: HTMLElement;
	readonly input: InputBox;
	readonly hint: HTMLElement;
}

export interface ICloudProjectAutomationFormCallbacks {
	/** Resolves `true` when the automation was saved, which closes the form. */
	save(input: ICloudProjectAutomationInput): Promise<boolean>;
	cancel(): void;
}

/** The form to create or edit one automation. Everything it shows is set as text, never as markup. */
export class CloudProjectAutomationForm extends Disposable {

	private readonly _name: InputBox;
	private readonly _nameError: HTMLElement;
	private readonly _prompt: InputBox;
	private readonly _promptError: HTMLElement;
	private readonly _schedules: IScheduleRow[] = [];
	private readonly _schedulesContainer: HTMLElement;
	private readonly _repositories: { readonly repositoryId: string; readonly checkbox: Checkbox }[] = [];
	private readonly _enabled: Checkbox;
	private readonly _saveButton: Button;
	private readonly _rowStore = this._register(new DisposableStore());
	private readonly _eventTriggers: readonly CloudProjectAutomationTrigger[];
	private _saving = false;

	readonly element: HTMLElement;

	constructor(
		container: HTMLElement,
		project: ICloudProject,
		_automation: ICloudProjectAutomationDetails | undefined,
		private readonly _callbacks: ICloudProjectAutomationFormCallbacks,
		@IContextViewService private readonly _contextViewService: IContextViewService,
	) {
		super();
		this._eventTriggers = _automation?.triggers.filter(trigger => trigger.kind === 'event') ?? [];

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
		this._name.inputElement.maxLength = MAX_AUTOMATION_NAME_LENGTH;
		this._name.value = _automation?.name ?? '';
		this._nameError = nameLabel.error;

		const promptLabel = this._field(localize('cloudProjects.automations.form.prompt', "Instructions"));
		this._prompt = this._register(new InputBox(promptLabel.field, this._contextViewService, {
			ariaLabel: localize('cloudProjects.automations.form.prompt', "Instructions"),
			placeholder: localize('cloudProjects.automations.form.promptPlaceholder', "Describe what the automation should do each time it runs"),
			flexibleHeight: true,
			flexibleMaxHeight: 240,
			inputBoxStyles: defaultInputBoxStyles,
		}));
		this._prompt.inputElement.maxLength = MAX_AUTOMATION_PROMPT_LENGTH;
		this._prompt.value = _automation?.prompt ?? '';
		this._promptError = promptLabel.error;

		const schedulesSection = dom.append(this.element, dom.$('.form-section'));
		dom.append(schedulesSection, dom.$('.form-label', undefined, localize('cloudProjects.automations.form.schedules', "Schedules")));
		this._schedulesContainer = dom.append(schedulesSection, dom.$('.schedules'));
		for (const trigger of _automation?.triggers ?? []) {
			if (trigger.kind === 'schedule') {
				this._addSchedule(trigger.cron);
			}
		}
		const addSchedule = this._register(new Button(schedulesSection, { ...defaultButtonStyles, secondary: true }));
		addSchedule.label = localize('cloudProjects.automations.form.addSchedule', "Add Schedule");
		this._register(addSchedule.onDidClick(() => this._addSchedule('', true)));

		if (this._eventTriggers.length) {
			const events = dom.append(this.element, dom.$('.form-section'));
			dom.append(events, dom.$('.form-label', undefined, localize('cloudProjects.automations.form.events', "Other Triggers")));
			dom.append(events, dom.$('.form-hint', undefined, localize('cloudProjects.automations.form.eventsHint', "These start the automation on an event. They are kept as they are.")));
			const list = dom.append(events, dom.$('ul.event-triggers'));
			for (const trigger of this._eventTriggers) {
				dom.append(list, dom.$('li', undefined, trigger.kind === 'event' ? trigger.event : ''));
			}
		}

		const repositories = project.repositories.repositories;
		if (repositories.length) {
			const section = dom.append(this.element, dom.$('.form-section', { role: 'group' }));
			const label = dom.append(section, dom.$('.form-label', undefined, localize('cloudProjects.automations.form.repositories', "Repositories")));
			section.setAttribute('aria-label', label.textContent ?? '');
			for (const repository of repositories) {
				const selected = _automation?.repositoryIds.includes(repository.repositoryId) ?? false;
				const checkbox = this._register(new Checkbox(repository.fullName, selected, defaultCheckboxStyles));
				const row = dom.append(section, dom.$('.checkbox-row'));
				row.appendChild(checkbox.domNode);
				dom.append(row, dom.$('span.checkbox-label', undefined, repository.fullName));
				this._repositories.push({ repositoryId: repository.repositoryId, checkbox });
			}
		}

		const enabledRow = dom.append(this.element, dom.$('.form-section.checkbox-row'));
		this._enabled = this._register(new Checkbox(localize('cloudProjects.automations.form.enabled', "Enabled"), _automation?.enabled ?? true, defaultCheckboxStyles));
		enabledRow.appendChild(this._enabled.domNode);
		dom.append(enabledRow, dom.$('span.checkbox-label', undefined, localize('cloudProjects.automations.form.enabled', "Enabled")));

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

	private _field(label: string): { readonly field: HTMLElement; readonly error: HTMLElement } {
		const section = dom.append(this.element, dom.$('.form-section'));
		dom.append(section, dom.$('.form-label', undefined, label));
		const field = dom.append(section, dom.$('.form-field'));
		const error = dom.append(section, dom.$('.form-error', { role: 'alert' }));
		return { field, error };
	}

	private _addSchedule(cron: string, focus = false): void {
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
		const row: IScheduleRow = { element, input, hint };
		const remove = store.add(new Button(line, { ...defaultButtonStyles, secondary: true }));
		remove.label = localize('cloudProjects.automations.form.removeSchedule', "Remove");
		store.add(remove.onDidClick(() => {
			this._schedules.splice(this._schedules.indexOf(row), 1);
			element.remove();
			this._rowStore.delete(store);
		}));
		store.add(input.onDidChange(() => this._updateScheduleHint(row)));
		this._schedules.push(row);
		this._updateScheduleHint(row);
		if (focus) {
			input.focus();
		}
	}

	private _updateScheduleHint(row: IScheduleRow, showEmpty = false): void {
		const value = row.input.value;
		const error = value.trim() || showEmpty ? validateCloudProjectCron(value) : undefined;
		row.hint.classList.toggle('form-error', !!error);
		row.hint.textContent = error ?? (value.trim() ? describeCloudProjectCron(value) : '');
		row.input.inputElement.setAttribute('aria-invalid', error ? 'true' : 'false');
	}

	private _collect(): ICloudProjectAutomationInput {
		const triggers: CloudProjectAutomationTrigger[] = [
			...this._schedules.map((row): CloudProjectAutomationTrigger => ({ kind: 'schedule', cron: row.input.value.trim() })),
			...this._eventTriggers,
		];
		return {
			name: this._name.value.trim(),
			prompt: this._prompt.value.trim(),
			triggers,
			repositoryIds: this._repositories.filter(entry => entry.checkbox.checked).map(entry => entry.repositoryId),
			enabled: this._enabled.checked,
		};
	}

	private async _submit(): Promise<void> {
		if (this._saving) {
			return;
		}
		const input = this._collect();
		const errors = validateCloudProjectAutomationInput(input);
		this._nameError.textContent = errors.name ?? '';
		this._promptError.textContent = errors.prompt ?? '';
		this._schedules.forEach(row => this._updateScheduleHint(row, true));
		if (errors.hasErrors) {
			const firstInvalid = errors.name ? this._name : errors.prompt ? this._prompt : this._schedules.find((_, index) => errors.cron[index] !== undefined)?.input;
			firstInvalid?.focus();
			return;
		}
		this._saving = true;
		this._saveButton.enabled = false;
		try {
			await this._callbacks.save(input);
		} finally {
			this._saving = false;
			this._saveButton.enabled = true;
		}
	}
}
