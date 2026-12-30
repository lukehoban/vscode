/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../../nls.js';
import { createCloudProjectsCommandId } from './cloudProjects.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { ICloudProjectsDataProvider } from './cloudProjectsDataClient.js';
import {
	ICloudProjectMemory,
	ICloudProjectSettings,
	ICloudProjectsAccountSettings,
	ICloudProjectsEnvironment,
	ICloudProjectsModel,
	ICloudProjectsUserGrant,
	ICloudProjectWorkerLimit,
} from './cloudProjectsDataModels.js';
import { classifyCloudProjectsError, CloudProjectAutonomy, CloudProjectErrorKind } from './cloudProjectsManagement.js';
import { CloudProjectsWriteResult, CloudProjectsWriteStatus, ICloudProjectsWriteUi, runCloudProjectsWrite } from './cloudProjectsWriteRunner.js';

/** A client-side guard so an oversized memory is refused before it is sent. The service remains the authority. */
export const CLOUD_PROJECT_MEMORY_MAX_LENGTH = 20000;

/** The autonomy levels offered when the service does not supply its own. */
export const cloudProjectAutonomyChoices: readonly string[] = [CloudProjectAutonomy.Supervised, CloudProjectAutonomy.Balanced, CloudProjectAutonomy.Autonomous];

/** The reasons a view of settings has nothing to show. */
export type CloudProjectsSettingsFailure =
	| { readonly kind: 'signedOut' }
	| { readonly kind: 'notAuthorized' }
	| { readonly kind: 'notFound' }
	| { readonly kind: 'error'; readonly message: string };

export function toCloudProjectsSettingsFailure(error: unknown): CloudProjectsSettingsFailure {
	switch (classifyCloudProjectsError(error)) {
		case CloudProjectErrorKind.SignedOut:
			return { kind: 'signedOut' };
		case CloudProjectErrorKind.NotAuthorized:
			return { kind: 'notAuthorized' };
		case CloudProjectErrorKind.NotFound:
			return { kind: 'notFound' };
		default:
			return { kind: 'error', message: error instanceof Error ? error.message : String(error) };
	}
}

export interface ICloudProjectSettingsData {
	readonly settings: ICloudProjectSettings;
	readonly workerLimit: ICloudProjectWorkerLimit;
	readonly memory: ICloudProjectMemory;
	readonly stopped: boolean;
	/** True when the last stop request could not be confirmed as complete; stopping again resends it. */
	readonly stopIncomplete: boolean;
}

export type CloudProjectSettingsState =
	| { readonly kind: 'loading' }
	| CloudProjectsSettingsFailure
	| { readonly kind: 'ready'; readonly data: ICloudProjectSettingsData };

export interface ICloudProjectSettingsModelOptions {
	readonly projectId: string;
	/** Whether the project can be changed at all: false for shared projects and read-only accounts. */
	readonly writable: boolean;
}

/** The outcome of a settings write, reported so the view can keep the user's draft and say what happened. */
export type CloudProjectSettingsWriteOutcome = CloudProjectsWriteStatus | 'invalid' | 'readOnly';

/**
 * Holds the settings of one project and applies changes to them. A write that fails because the data changed
 * (precondition failed) is never sent again: the settings are re-read and the user decides. A write whose
 * outcome is unknown is retried only with the identical command, so the service applies it at most once.
 */
export class CloudProjectSettingsModel extends Disposable {

	private readonly _onDidChange = this._register(new Emitter<void>());
	readonly onDidChange: Event<void> = this._onDidChange.event;

	private _state: CloudProjectSettingsState = { kind: 'loading' };
	private _generation = 0;
	private _stopCommandId: string | undefined;
	private _stopIncomplete = false;
	private _busy = false;

	constructor(
		private readonly _options: ICloudProjectSettingsModelOptions,
		private readonly _data: ICloudProjectsDataProvider,
		private readonly _ui: ICloudProjectsWriteUi,
	) {
		super();
	}

	get state(): CloudProjectSettingsState {
		return this._state;
	}

	get projectId(): string {
		return this._options.projectId;
	}

	get writable(): boolean {
		return this._options.writable;
	}

	/** Whether a change is being applied. Changes are applied one at a time. */
	get busy(): boolean {
		return this._busy;
	}

	/** Reads the settings. A slower earlier read never replaces the result of a later one. */
	async load(options: { readonly showLoading?: boolean } = {}): Promise<void> {
		const generation = ++this._generation;
		if (options.showLoading) {
			this._setState({ kind: 'loading' });
		}
		const projectId = this._options.projectId;
		const [settings, workerLimit, memory, stop] = await Promise.allSettled([
			this._data.getProjectSettings(projectId),
			this._data.getWorkerLimit(projectId),
			this._data.getMemory(projectId),
			this._data.getStopState(projectId),
		]);
		if (generation !== this._generation) {
			return;
		}
		if (settings.status === 'rejected') {
			this._setState(toCloudProjectsSettingsFailure(settings.reason));
			return;
		}
		// The dedicated endpoints are fresher than the summary, and the summary fills in when they cannot be read.
		const summary = settings.value;
		this._setState({
			kind: 'ready',
			data: {
				settings: summary,
				workerLimit: workerLimit.status === 'fulfilled' ? workerLimit.value : { workerLimit: summary.workerLimit, version: summary.version },
				memory: memory.status === 'fulfilled' ? memory.value : { memory: summary.memory ?? '', version: summary.version },
				stopped: stop.status === 'fulfilled' ? stop.value.stopped : summary.stopped,
				stopIncomplete: this._stopIncomplete,
			},
		});
	}

	/** Sets how much the coordinator may do on its own in one repository. */
	setRepositoryAutonomy(repositoryId: string, autonomy: string): Promise<CloudProjectSettingsWriteOutcome> {
		const ready = this._readyData();
		if (!ready) {
			return Promise.resolve('readOnly');
		}
		const version = ready.settings.version;
		return this._write(localize('cloudProjects.settings.autonomy.action', "Changing the autonomy"),
			commandId => this._data.setRepositoryAutonomy(this._options.projectId, repositoryId, autonomy, { commandId, version }));
	}

	/** The highest worker limit the service accepts, if it says. */
	getMaxWorkerLimit(): number | undefined {
		return this._state.kind === 'ready' ? this._state.data.workerLimit.maxWorkerLimit : undefined;
	}

	/** Returns why the worker limit is not acceptable, or `undefined` when it is. */
	validateWorkerLimit(value: number): string | undefined {
		const max = this.getMaxWorkerLimit();
		if (!Number.isInteger(value) || value < 1) {
			return localize('cloudProjects.settings.workerLimit.invalid', "Enter a whole number of at least 1.");
		}
		if (max !== undefined && value > max) {
			return localize('cloudProjects.settings.workerLimit.tooHigh', "The worker limit can be at most {0}.", max);
		}
		return undefined;
	}

	async setWorkerLimit(value: number): Promise<CloudProjectSettingsWriteOutcome> {
		const ready = this._readyData();
		if (!ready) {
			return 'readOnly';
		}
		if (this.validateWorkerLimit(value)) {
			return 'invalid';
		}
		const version = ready.workerLimit.version ?? ready.settings.version;
		return this._write(localize('cloudProjects.settings.workerLimit.action', "Changing the worker limit"),
			commandId => this._data.setWorkerLimit(this._options.projectId, value, { commandId, version }));
	}

	/** Returns why the memory is not acceptable, or `undefined` when it is. */
	validateMemory(memory: string): string | undefined {
		return memory.length > CLOUD_PROJECT_MEMORY_MAX_LENGTH
			? localize('cloudProjects.settings.memory.tooLong', "The memory can be at most {0} characters long.", CLOUD_PROJECT_MEMORY_MAX_LENGTH)
			: undefined;
	}

	async saveMemory(memory: string): Promise<CloudProjectSettingsWriteOutcome> {
		const ready = this._readyData();
		if (!ready) {
			return 'readOnly';
		}
		if (this.validateMemory(memory)) {
			return 'invalid';
		}
		const version = ready.memory.version ?? ready.settings.version;
		return this._write(localize('cloudProjects.settings.memory.action', "Saving the project memory"),
			commandId => this._data.setMemory(this._options.projectId, memory, { commandId, version }));
	}

	/**
	 * Stops the project. A stopped project holds commands and pauses automations but keeps running turns going,
	 * so those are cancelled as well. If the service reports the stop as incomplete, stopping again sends the same
	 * request until it completes.
	 */
	async stop(): Promise<CloudProjectSettingsWriteOutcome> {
		if (!this._readyData()) {
			return 'readOnly';
		}
		const projectId = this._options.projectId;
		return this._write(localize('cloudProjects.settings.stop.action', "Stopping the project"), async () => {
			const running = await this._data.listSessionSummaries('active');
			const runningSessionIds = running.filter(session => session.projectId === projectId && session.activeTurnId !== undefined).map(session => session.sessionId);
			const commandId = this._stopCommandId ??= createCloudProjectsCommandId();
			try {
				await this._data.stopProject(projectId, { commandId, runningSessionIds });
				this._stopCommandId = undefined;
				this._stopIncomplete = false;
			} catch (error) {
				if (error instanceof CloudProjectsApiError && error.code === 'project_stop_incomplete') {
					this._stopIncomplete = true;
				} else if (!(error instanceof CloudProjectsApiError && error.outcomeUnknown)) {
					this._stopCommandId = undefined;
				}
				throw error;
			}
		});
	}

	resume(): Promise<CloudProjectSettingsWriteOutcome> {
		if (!this._readyData()) {
			return Promise.resolve('readOnly');
		}
		return this._write(localize('cloudProjects.settings.resume.action', "Resuming the project"), async commandId => {
			await this._data.resumeProject(this._options.projectId, { commandId });
			this._stopIncomplete = false;
		});
	}

	private _setState(state: CloudProjectSettingsState): void {
		this._state = state;
		this._onDidChange.fire();
	}

	private _readyData(): ICloudProjectSettingsData | undefined {
		return this._options.writable && !this._busy && this._state.kind === 'ready' ? this._state.data : undefined;
	}

	private async _write(label: string, perform: (commandId: string) => Promise<void>): Promise<CloudProjectSettingsWriteOutcome> {
		this._busy = true;
		this._onDidChange.fire();
		let result: CloudProjectsWriteResult<void>;
		try {
			result = await runCloudProjectsWrite(this._ui, label, perform);
		} finally {
			this._busy = false;
		}
		// Whatever happened, the service is the source of truth now, so read it back rather than guess.
		await this.load();
		this._onDidChange.fire();
		return result.status;
	}
}

export type CloudProjectsAccountState =
	| { readonly kind: 'loading' }
	| CloudProjectsSettingsFailure
	| {
		readonly kind: 'ready';
		readonly settings: ICloudProjectsAccountSettings;
		/** Not readable by every account; the rest of the account settings stay usable. */
		readonly grant: ICloudProjectsUserGrant | undefined;
		readonly environments: readonly ICloudProjectsEnvironment[] | undefined;
		readonly models: readonly ICloudProjectsModel[] | undefined;
	};

/** The account-level settings: defaults for new work, whether access is granted, and the environments available. */
export class CloudProjectsAccountSettingsModel extends Disposable {

	private readonly _onDidChange = this._register(new Emitter<void>());
	readonly onDidChange: Event<void> = this._onDidChange.event;

	private _state: CloudProjectsAccountState = { kind: 'loading' };
	private _generation = 0;
	private _busy = false;

	constructor(
		private readonly _writable: boolean,
		private readonly _data: ICloudProjectsDataProvider,
		private readonly _ui: ICloudProjectsWriteUi,
	) {
		super();
	}

	get state(): CloudProjectsAccountState {
		return this._state;
	}

	get writable(): boolean {
		return this._writable;
	}

	get busy(): boolean {
		return this._busy;
	}

	async load(options: { readonly showLoading?: boolean } = {}): Promise<void> {
		const generation = ++this._generation;
		if (options.showLoading) {
			this._setState({ kind: 'loading' });
		}
		const [settings, grant, environments, models] = await Promise.allSettled([
			this._data.getAccountSettings(),
			this._data.getUserGrant(),
			this._data.listEnvironments(),
			this._data.listCopilotModels(),
		]);
		if (generation !== this._generation) {
			return;
		}
		if (settings.status === 'rejected') {
			this._setState(toCloudProjectsSettingsFailure(settings.reason));
			return;
		}
		this._setState({
			kind: 'ready',
			settings: settings.value,
			grant: grant.status === 'fulfilled' ? grant.value : undefined,
			environments: environments.status === 'fulfilled' ? environments.value : undefined,
			models: models.status === 'fulfilled' ? models.value : undefined,
		});
	}

	/** Changes the defaults. Only the given fields change; the others keep the values that were read. */
	async update(change: Partial<Omit<ICloudProjectsAccountSettings, 'version'>>): Promise<CloudProjectSettingsWriteOutcome> {
		const state = this._state;
		if (!this._writable || this._busy || state.kind !== 'ready') {
			return 'readOnly';
		}
		const { version, ...current } = state.settings;
		this._busy = true;
		this._onDidChange.fire();
		let result: CloudProjectsWriteResult<void>;
		try {
			result = await runCloudProjectsWrite(this._ui, localize('cloudProjects.account.action', "Saving the account settings"),
				commandId => this._data.setAccountSettings({ ...current, ...change }, { commandId, version }));
		} finally {
			this._busy = false;
		}
		await this.load();
		this._onDidChange.fire();
		return result.status;
	}

	private _setState(state: CloudProjectsAccountState): void {
		this._state = state;
		this._onDidChange.fire();
	}
}
