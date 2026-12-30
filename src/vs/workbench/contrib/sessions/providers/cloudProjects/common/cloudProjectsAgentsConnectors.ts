/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../../nls.js';
import { CLOUD_PROJECT_AGENT_PROMPT_MAX_BYTES, getCloudProjectsConsentUrl, ICloudProjectConnector, ICloudProjectSystemAgent, ICloudProjectSystemAgents, isCloudProjectsPersonTokenRequired } from './cloudProjectsAgentsConnectorsModels.js';
import { ICloudProjectsDataProvider } from './cloudProjectsDataClient.js';
import { CloudProjectsSettingsFailure, CloudProjectSettingsWriteOutcome, getCloudProjectsUtf8ByteLength, toCloudProjectsSettingsFailure } from './cloudProjectsSettingsModel.js';
import { CloudProjectsWriteStatus, ICloudProjectsWriteUi, runCloudProjectsWrite } from './cloudProjectsWriteRunner.js';

/** What a settings section shows. */
export type CloudProjectsSectionState<T> =
	| { readonly kind: 'loading' }
	| CloudProjectsSettingsFailure
	| { readonly kind: 'ready'; readonly data: T; readonly readOnlyForNow: boolean };

abstract class CloudProjectsSectionModel<T> extends Disposable {

	private readonly _onDidChange = this._register(new Emitter<void>());
	readonly onDidChange: Event<void> = this._onDidChange.event;

	private _state: CloudProjectsSectionState<T> = { kind: 'loading' };
	private _generation = 0;
	private _busy = false;
	private _blocked = false;
	private _blockedMessage: string | undefined;

	constructor(protected readonly _data: ICloudProjectsDataProvider, protected readonly _ui: ICloudProjectsWriteUi, private readonly _writable: boolean) {
		super();
	}

	get state(): CloudProjectsSectionState<T> {
		return this._state;
	}

	get busy(): boolean {
		return this._busy;
	}

	/** Whether the section can be changed: the account allows it, no change is running, and the service has not refused changes from this client. */
	get editable(): boolean {
		return this._writable && !this._busy && !this._blocked;
	}

	/** The service's own explanation once it refused the change, shown as it is. */
	get blockedMessage(): string | undefined {
		return this._blockedMessage;
	}

	/** True once the service said the change needs the person's own sign-in. */
	get blocked(): boolean {
		return this._blocked;
	}

	protected abstract _read(): Promise<T>;

	async load(options: { readonly showLoading?: boolean } = {}): Promise<void> {
		const generation = ++this._generation;
		if (options.showLoading) {
			this._set({ kind: 'loading' });
		}
		try {
			const data = await this._read();
			if (generation === this._generation) {
				this._set({ kind: 'ready', data, readOnlyForNow: this._blocked });
			}
		} catch (error) {
			if (generation !== this._generation) {
				return;
			}
			if (isCloudProjectsPersonTokenRequired(error)) {
				this._blocked = true;
				this._blockedMessage = (error as Error).message;
			}
			this._set(toCloudProjectsSettingsFailure(error));
		}
	}

	private _set(state: CloudProjectsSectionState<T>): void {
		this._state = state;
		this._onDidChange.fire();
	}

	/**
	 * Applies one change. A conflict re-reads the data and never resends. A refusal that needs the person's own
	 * sign-in keeps the section readable and says so. An unconfirmed write is retried only when the person agrees.
	 */
	protected async _write<R>(label: string, perform: (commandId: string) => Promise<R>, options: { readonly askToResend?: boolean } = {}): Promise<{ readonly outcome: CloudProjectSettingsWriteOutcome; readonly value?: R }> {
		if (!this.editable) {
			return { outcome: 'readOnly' };
		}
		this._busy = true;
		this._onDidChange.fire();
		try {
			let refused: string | undefined;
			// A write that cannot safely be sent twice is never resent, so the person is not offered that.
			const ui: ICloudProjectsWriteUi = options.askToResend === false ? { showError: message => this._ui.showError(message), confirmRetryAfterUnknownOutcome: async () => false } : this._ui;
			const result = await runCloudProjectsWrite(ui, label, async commandId => {
				try {
					return await perform(commandId);
				} catch (error) {
					if (isCloudProjectsPersonTokenRequired(error)) {
						refused = (error as Error).message;
						return undefined;
					}
					throw error;
				}
			}, undefined, { conflictIsStale: true });
			if (refused !== undefined) {
				this._blocked = true;
				this._blockedMessage = refused;
				this._ui.showError(refused);
				return { outcome: CloudProjectsWriteStatus.Failed };
			}
			if (result.status === CloudProjectsWriteStatus.Succeeded) {
				return { outcome: CloudProjectsWriteStatus.Succeeded, value: result.value as R };
			}
			return { outcome: result.status };
		} finally {
			this._busy = false;
		}
	}

	/** Reads again after a write, so the section shows what the service has. */
	protected async _reload(): Promise<void> {
		await this.load();
	}
}

/** The built-in agents of one project, with their instructions and whether they are on. */
export class CloudProjectSystemAgentsModel extends CloudProjectsSectionModel<ICloudProjectSystemAgents> {

	constructor(private readonly _projectId: string, writable: boolean, data: ICloudProjectsDataProvider, ui: ICloudProjectsWriteUi) {
		super(data, ui, writable);
	}

	protected _read(): Promise<ICloudProjectSystemAgents> {
		return this._data.listSystemAgents(this._projectId);
	}

	get maxPromptBytes(): number {
		const state = this.state;
		return (state.kind === 'ready' ? state.data.maxPromptBytes : undefined) ?? CLOUD_PROJECT_AGENT_PROMPT_MAX_BYTES;
	}

	/** Returns why the instructions are not acceptable, or `undefined` when they are. The limit counts bytes. */
	validatePrompt(prompt: string): string | undefined {
		const max = this.maxPromptBytes;
		return getCloudProjectsUtf8ByteLength(prompt) > max
			? localize('cloudProjects.agents.promptTooLong', "The instructions can be at most {0} bytes long.", max)
			: undefined;
	}

	private _agent(role: string): ICloudProjectSystemAgent | undefined {
		const state = this.state;
		return state.kind === 'ready' ? state.data.agents.find(agent => agent.role === role) : undefined;
	}

	/** Saves the instructions. On any outcome but success the caller keeps the draft; a conflict reads the latest and is not resent. */
	async savePrompt(role: string, prompt: string): Promise<CloudProjectSettingsWriteOutcome> {
		return this._change(role, localize('cloudProjects.agents.saveAction', "Saving the instructions"), { prompt }, this.validatePrompt(prompt));
	}

	async setEnabled(role: string, enabled: boolean): Promise<CloudProjectSettingsWriteOutcome> {
		return this._change(role, localize('cloudProjects.agents.enableAction', "Changing the agent"), { enabled }, undefined);
	}

	private async _change(role: string, label: string, change: { readonly prompt: string } | { readonly enabled: boolean }, invalid: string | undefined): Promise<CloudProjectSettingsWriteOutcome> {
		const revisionId = this._agent(role)?.revisionId;
		if (!revisionId) {
			return 'readOnly';
		}
		if (invalid) {
			return 'invalid';
		}
		const { outcome } = await this._write(label, () => this._data.saveSystemAgent(this._projectId, role, change, { revisionId }), { askToResend: false });
		await this._reload();
		// The write is not resent, so after a lost answer or a conflict the re-read says whether our own change is in.
		if ((outcome === 'unknown' || outcome === 'conflict') && this._matches(role, change)) {
			return CloudProjectsWriteStatus.Succeeded;
		}
		return outcome;
	}

	private _matches(role: string, change: { readonly prompt: string } | { readonly enabled: boolean }): boolean {
		const agent = this._agent(role);
		if (!agent) {
			return false;
		}
		return typeof (change as { prompt?: string }).prompt === 'string' ? agent.prompt === (change as { prompt: string }).prompt : agent.enabled === (change as { enabled: boolean }).enabled;
	}

	/** Puts the default instructions back. The caller asks the person first. */
	async restoreDefault(role: string): Promise<CloudProjectSettingsWriteOutcome> {
		if (!this._agent(role)) {
			return 'readOnly';
		}
		const { outcome } = await this._write(localize('cloudProjects.agents.restoreAction', "Restoring the default instructions"), commandId => this._data.restoreSystemAgent(this._projectId, role, { commandId }));
		await this._reload();
		return outcome;
	}
}

/** The connectors of the account. */
export class CloudProjectConnectorsModel extends CloudProjectsSectionModel<readonly ICloudProjectConnector[]> {

	/** Consent addresses by connector, kept until the person has used them or refreshed. */
	private readonly _consent = new Map<string, string>();

	protected _read(): Promise<readonly ICloudProjectConnector[]> {
		return this._data.listConnectors();
	}

	/** The https address where the person finishes connecting the connector, if the service asked for consent. */
	getConsentUrl(name: string): string | undefined {
		return this._consent.get(name);
	}

	clearConsent(name: string): void {
		this._consent.delete(name);
	}

	async connect(name: string): Promise<CloudProjectSettingsWriteOutcome> {
		const { outcome, value } = await this._write(localize('cloudProjects.connectors.connectAction', "Connecting"), commandId => this._data.connectConnector(name, { commandId }));
		const consentUrl = getCloudProjectsConsentUrl(value?.consentUrl);
		if (consentUrl) {
			this._consent.set(name, consentUrl);
		}
		await this._reload();
		return outcome;
	}

	/** Disconnects. The caller asks the person first. */
	async disconnect(name: string): Promise<CloudProjectSettingsWriteOutcome> {
		const { outcome } = await this._write(localize('cloudProjects.connectors.disconnectAction', "Disconnecting"), commandId => this._data.disconnectConnector(name, { commandId }));
		this._consent.delete(name);
		await this._reload();
		return outcome;
	}
}
