/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { status } from '../../../../../base/browser/ui/aria/aria.js';
import { Button } from '../../../../../base/browser/ui/button/button.js';
import { InputBox } from '../../../../../base/browser/ui/inputbox/inputBox.js';
import { Disposable, DisposableStore } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { IClipboardService } from '../../../../../platform/clipboard/common/clipboardService.js';
import { IContextViewService } from '../../../../../platform/contextview/browser/contextView.js';
import { IDialogService } from '../../../../../platform/dialogs/common/dialogs.js';
import { defaultButtonStyles, defaultInputBoxStyles } from '../../../../../platform/theme/browser/defaultStyles.js';
import { CloudProjectAutomationsModel, CloudProjectCredentialWriteStatus, MAX_AUTOMATION_CREDENTIALS, validateCloudProjectCredential } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutomationsModel.js';
import { CloudProjectAutomationCredentialInput, ICloudProjectAutomation, ICloudProjectAutomationCredential } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutomationsTypes.js';
import { sanitizeCloudProjectsText } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsDataModels.js';
import { CloudProjectsWriteStatus } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsWriteRunner.js';
import { appendSelect } from './cloudProjectViewUtils.js';

/**
 * Manages the credentials of one automation: identity (OIDC) audiences and write-only secrets. The panel keeps its inputs
 * while the list is read again, so a refresh does not discard what is being typed. A secret is cleared from its input as
 * soon as it is sent, and it is never stored, logged or shown again.
 */
export class CloudProjectAutomationCredentialsPanel extends Disposable {

	private readonly _listStore = this._register(new DisposableStore());
	private readonly _list: HTMLElement;
	private readonly _error: HTMLElement;
	private readonly _name: InputBox;
	private readonly _kind: HTMLSelectElement;
	private readonly _audience: InputBox;
	private readonly _secret: InputBox;
	private readonly _audienceField: HTMLElement;
	private readonly _secretField: HTMLElement;
	private readonly _save: Button;
	private readonly _formSections: HTMLElement[] = [];
	private readonly _removeButtons = new Map<string, HTMLElement>();
	private _sending = false;

	readonly element: HTMLElement;

	constructor(
		container: HTMLElement,
		private readonly _automation: ICloudProjectAutomation,
		private readonly _model: CloudProjectAutomationsModel,
		private readonly _onClose: () => void,
		@IContextViewService contextViewService: IContextViewService,
		@IDialogService private readonly _dialogService: IDialogService,
		@IClipboardService private readonly _clipboardService: IClipboardService,
	) {
		super();
		this.element = dom.append(container, dom.$('.cloud-project-automation-form.cloud-project-automation-credentials', { role: 'group', 'aria-label': localize('cloudProjects.automations.credentials.label', "Credentials for {0}", _automation.name) }));
		dom.append(this.element, dom.$('h2.form-title', undefined, localize('cloudProjects.automations.credentials.title', "Credentials")));
		dom.append(this.element, dom.$('.form-hint', undefined, localize('cloudProjects.automations.credentials.hint', "{0}. Only the owner of the automation can see and change its credentials. A secret can be replaced but never read back.", _automation.name)));
		this._list = dom.append(this.element, dom.$('.credentials-list'));
		this._error = dom.append(this.element, dom.$('.form-error', { role: 'alert' }));

		const add = dom.append(this.element, dom.$('.form-section'));
		this._formSections.push(add);
		dom.append(add, dom.$('.form-label', undefined, localize('cloudProjects.automations.credentials.add', "Add or Replace a Credential")));
		const nameField = dom.append(add, dom.$('.form-field'));
		this._name = this._register(new InputBox(nameField, contextViewService, {
			ariaLabel: localize('cloudProjects.automations.credentials.name', "Credential name"),
			placeholder: localize('cloudProjects.automations.credentials.namePlaceholder', "Name, for example deploy_token"),
			inputBoxStyles: defaultInputBoxStyles,
		}));
		this._kind = appendSelect(add, localize('cloudProjects.automations.credentials.kind', "Credential type")).select;
		dom.append(this._kind, dom.$<HTMLOptionElement>('option', { value: 'oidc' }, localize('cloudProjects.automations.credentials.kind.oidc', "Identity token (OIDC)")));
		dom.append(this._kind, dom.$<HTMLOptionElement>('option', { value: 'secret' }, localize('cloudProjects.automations.credentials.kind.secret', "Secret")));
		this._audienceField = dom.append(add, dom.$('.form-field'));
		this._audience = this._register(new InputBox(this._audienceField, contextViewService, {
			ariaLabel: localize('cloudProjects.automations.credentials.audience', "Audience"),
			placeholder: localize('cloudProjects.automations.credentials.audiencePlaceholder', "Audience of the identity token"),
			inputBoxStyles: defaultInputBoxStyles,
		}));
		this._secretField = dom.append(add, dom.$('.form-field'));
		this._secret = this._register(new InputBox(this._secretField, contextViewService, {
			ariaLabel: localize('cloudProjects.automations.credentials.secret', "Secret value"),
			placeholder: localize('cloudProjects.automations.credentials.secretPlaceholder', "Secret value"),
			type: 'password',
			inputBoxStyles: defaultInputBoxStyles,
		}));
		const actions = dom.append(this.element, dom.$('.form-actions'));
		this._save = this._register(new Button(actions, { ...defaultButtonStyles }));
		this._formSections.push(this._save.element);
		this._save.label = localize('cloudProjects.automations.credentials.save', "Save Credential");
		const close = this._register(new Button(actions, { ...defaultButtonStyles, secondary: true }));
		close.label = localize('cloudProjects.automations.credentials.close', "Close");

		const syncKind = () => {
			const isSecret = this._kind.value === 'secret';
			this._audienceField.style.display = isSecret ? 'none' : '';
			this._secretField.style.display = isSecret ? '' : 'none';
		};
		this._register(dom.addDisposableListener(this._kind, dom.EventType.CHANGE, syncKind));
		syncKind();
		this._register(this._save.onDidClick(() => void this._submit()));
		this._register(close.onDidClick(() => {
			this._clearSecret();
			this._onClose();
		}));
		this._register(this._model.onDidChange(() => this._renderList()));
		this._renderList();
		void this._model.loadCredentials(_automation);
	}

	focus(): void {
		this._name.focus();
	}

	private _clearSecret(): void {
		this._secret.value = '';
	}

	private async _submit(): Promise<void> {
		if (this._sending) {
			return;
		}
		const name = this._name.value.trim();
		const input: CloudProjectAutomationCredentialInput = this._kind.value === 'secret'
			? { kind: 'secret', value: this._secret.value }
			: { kind: 'oidc', audience: this._audience.value.trim() };
		const state = this._model.getCredentials(this._automation);
		const existing = state?.kind === 'ready' ? state.credentials.items.map(item => item.name) : [];
		const invalid = validateCloudProjectCredential(name, input, existing);
		this._error.textContent = invalid ?? '';
		if (invalid) {
			this._focusField(name, input);
			return;
		}
		// The secret leaves the form before it is sent, whatever the outcome.
		this._clearSecret();
		this._sending = true;
		this._save.enabled = false;
		try {
			const result = await this._model.saveCredential(this._automation, name, input);
			if (result === CloudProjectCredentialWriteStatus.Saved) {
				this._name.value = '';
				this._audience.value = '';
				status(localize('cloudProjects.automations.credentials.saved', "Credential saved."));
			} else if (result === CloudProjectCredentialWriteStatus.Unconfirmed) {
				status(localize('cloudProjects.automations.credentials.notConfirmed', "The credential was not confirmed. Check the list."));
			}
		} finally {
			this._sending = false;
			this._save.enabled = true;
		}
	}

	private _focusField(name: string, input: CloudProjectAutomationCredentialInput): void {
		if (validateCloudProjectCredential(name, undefined, [])) {
			this._name.focus();
		} else if (input.kind === 'secret') {
			this._secret.focus();
		} else {
			this._audience.focus();
		}
	}

	private _renderList(): void {
		const active = dom.getActiveElement();
		const focusedName = this._list.contains(active) ? (active as HTMLElement | null)?.dataset.credential : undefined;
		this._removeButtons.clear();
		this._listStore.clear();
		dom.clearNode(this._list);
		const state = this._model.getCredentials(this._automation);
		if (!state || state.kind === 'loading') {
			dom.append(this._list, dom.$('.automation-note', { role: 'status' }, localize('cloudProjects.automations.credentials.loading', "Loading credentials…")));
			return;
		}
		if (state.kind === 'unavailable') {
			dom.append(this._list, dom.$('.automation-note', { role: 'status' }, state.message));
			this._setFormVisible(false);
			return;
		}
		this._setFormVisible(true);
		if (state.kind === 'error') {
			dom.append(this._list, dom.$('.automation-note.error', { role: 'alert' }, state.message));
			const retry = this._listStore.add(new Button(this._list, { ...defaultButtonStyles, secondary: true, small: true }));
			retry.label = localize('cloudProjects.automations.credentials.retry', "Retry");
			this._listStore.add(retry.onDidClick(() => void this._model.loadCredentials(this._automation)));
			return;
		}
		const { items, oidcSubject } = state.credentials;
		if (oidcSubject) {
			const subject = dom.append(this._list, dom.$('.credential-subject'));
			dom.append(subject, dom.$('span', undefined, localize('cloudProjects.automations.credentials.subject', "Identity token subject: {0}", sanitizeCloudProjectsText(oidcSubject, 500))));
			const copy = this._listStore.add(new Button(subject, { ...defaultButtonStyles, secondary: true, small: true }));
			copy.label = localize('cloudProjects.automations.credentials.copySubject', "Copy Subject");
			this._listStore.add(copy.onDidClick(async () => {
				await this._clipboardService.writeText(oidcSubject);
				status(localize('cloudProjects.automations.credentials.subjectCopied', "Subject copied."));
			}));
		}
		if (!items.length) {
			dom.append(this._list, dom.$('.automation-note', { role: 'status' }, localize('cloudProjects.automations.credentials.empty', "This automation has no credentials.")));
		} else {
			dom.append(this._list, dom.$('.automation-note', undefined, localize('cloudProjects.automations.credentials.count', "{0} of {1} credentials", items.length, MAX_AUTOMATION_CREDENTIALS)));
			const list = dom.append(this._list, dom.$('ul', { role: 'list' }));
			for (const item of items) {
				this._renderItem(list, item);
			}
		}
		if (focusedName) {
			this._removeButtons.get(focusedName)?.focus();
		}
	}

	private _renderItem(list: HTMLElement, item: ICloudProjectAutomationCredential): void {
		const row = dom.append(list, dom.$('li.run-row', { role: 'listitem' }));
		const kind = item.kind === 'oidc' ? localize('cloudProjects.automations.credentials.kind.oidcShort', "Identity token")
			: item.kind === 'secret' ? localize('cloudProjects.automations.credentials.kind.secretShort', "Secret") : sanitizeCloudProjectsText(item.kind, 100);
		const state = !item.configured ? localize('cloudProjects.automations.credentials.notConfigured', "not configured")
			: !item.available ? localize('cloudProjects.automations.credentials.unavailable', "unavailable") : localize('cloudProjects.automations.credentials.ready', "configured");
		const audience = item.audience ? localize('cloudProjects.automations.credentials.audienceLabel', ", audience {0}", sanitizeCloudProjectsText(item.audience, 300)) : '';
		dom.append(row, dom.$('span', undefined, localize('cloudProjects.automations.credentials.row', "{0}: {1}, {2}{3}", sanitizeCloudProjectsText(item.name, 100), kind, state, audience)));
		const remove = this._listStore.add(new Button(row, { ...defaultButtonStyles, secondary: true, small: true }));
		remove.label = localize('cloudProjects.automations.credentials.remove', "Remove");
		remove.element.dataset.credential = item.name;
		this._removeButtons.set(item.name, remove.element);
		remove.element.setAttribute('aria-label', localize('cloudProjects.automations.credentials.removeLabel', "Remove credential {0}", sanitizeCloudProjectsText(item.name, 100)));
		this._listStore.add(remove.onDidClick(() => void this._remove(item)));
	}

	private _setFormVisible(visible: boolean): void {
		for (const section of this._formSections) {
			section.style.display = visible ? '' : 'none';
		}
	}

	private async _remove(item: ICloudProjectAutomationCredential): Promise<void> {
		const { confirmed } = await this._dialogService.confirm({
			type: 'warning',
			message: localize('cloudProjects.automations.credentials.remove.confirm', "Remove the credential \"{0}\"?", sanitizeCloudProjectsText(item.name, 100)),
			detail: localize('cloudProjects.automations.credentials.remove.detail', "Runs of this automation will no longer be able to use it."),
			primaryButton: localize({ key: 'cloudProjects.automations.credentials.remove.button', comment: ['&& denotes a mnemonic'] }, "&&Remove"),
		});
		if (!confirmed) {
			return;
		}
		const result = await this._model.removeCredential(this._automation, item.name);
		if (result.status === CloudProjectsWriteStatus.Succeeded) {
			status(localize('cloudProjects.automations.credentials.removed', "Credential removed."));
		}
	}
}
