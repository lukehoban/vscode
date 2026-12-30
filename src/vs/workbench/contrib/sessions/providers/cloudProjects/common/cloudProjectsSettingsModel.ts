/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter, Event } from '../../../../../../base/common/event.js';
import { VSBuffer } from '../../../../../../base/common/buffer.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../../nls.js';
import { createCloudProjectsCommandId } from './cloudProjects.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { CLOUD_PROJECTS_MAX_ENABLED_ENVIRONMENTS, ICloudProjectsAutonomyChange, ICloudProjectsDataProvider } from './cloudProjectsDataClient.js';
import {
	ICloudProjectsEnvironments,
	ICloudProjectMemory,
	ICloudProjectSettings,
	ICloudProjectsAccountSettings,
	ICloudProjectsUserGrant,
	ICloudProjectWorkerLimit,
} from './cloudProjectsDataModels.js';
import { classifyCloudProjectsError, CloudProjectErrorKind } from './cloudProjectsManagement.js';
import { CloudProjectsWriteResult, CloudProjectsWriteStatus, ICloudProjectsWriteOptions, ICloudProjectsWriteUi, runCloudProjectsWrite } from './cloudProjectsWriteRunner.js';

/** The most UTF-8 bytes a memory holds when the service does not say. */
export const CLOUD_PROJECT_MEMORY_DEFAULT_MAX_BYTES = 8192;

/** The number of UTF-8 bytes of a text, which is what the memory limit counts. */
export function getCloudProjectsUtf8ByteLength(value: string): number {
	return VSBuffer.fromString(value).byteLength;
}

export const CLOUD_PROJECT_WORKER_LIMIT_MIN = 1;
export const CLOUD_PROJECTS_DAILY_WORKER_CAP_MAX = 1000;
export const CLOUD_PROJECTS_NEEDS_YOU_CAP_MIN = 1;
export const CLOUD_PROJECTS_NEEDS_YOU_CAP_MAX = 50;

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
export type CloudProjectSettingsWriteOutcome = CloudProjectsWriteStatus | 'invalid' | 'readOnly' | 'cancelled';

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
	private _resumeCommandId: string | undefined;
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
				workerLimit: workerLimit.status === 'fulfilled' ? workerLimit.value : { workerLimit: summary.workerLimit, version: undefined },
				memory: memory.status === 'fulfilled' ? memory.value : { memory: summary.memory ?? '', maxBytes: undefined, version: undefined },
				stopped: stop.status === 'fulfilled' ? stop.value.stopped : summary.stopped,
				stopIncomplete: this._stopIncomplete,
			},
		});
	}

	/** Sets how much the coordinator may do on its own in the project. `null` clears the level. */
	setProjectAutonomy(change: ICloudProjectsAutonomyChange & { readonly autonomy: string | null }): Promise<CloudProjectSettingsWriteOutcome> {
		const ready = this._readyData();
		if (!ready) {
			return Promise.resolve('readOnly');
		}
		const version = ready.settings.version;
		return this._write(localize('cloudProjects.settings.projectAutonomy.action', "Changing the autonomy of the project"),
			commandId => this._data.setProjectAutonomy(this._options.projectId, change, { commandId, version }));
	}

	/** Sets how much the coordinator may do on its own in one repository. Only offered when the service lists the repositories. */
	setRepositoryAutonomy(repositoryId: string, change: ICloudProjectsAutonomyChange): Promise<CloudProjectSettingsWriteOutcome> {
		const ready = this._readyData();
		const repository = ready?.settings.repositories?.find(candidate => candidate.repositoryId === repositoryId);
		if (!ready || !repository) {
			return Promise.resolve('readOnly');
		}
		const version = repository.etag;
		return this._write(localize('cloudProjects.settings.autonomy.action', "Changing the autonomy"),
			commandId => this._data.setRepositoryAutonomy(this._options.projectId, repositoryId, change, { commandId, version }));
	}

	/** The highest worker limit the service accepts, if it says. */
	getMaxWorkerLimit(): number | undefined {
		return this._state.kind === 'ready' ? this._state.data.workerLimit.maxWorkerLimit : undefined;
	}

	/** Returns why the worker limit is not acceptable, or `undefined` when it is. `null` removes the limit. */
	validateWorkerLimit(value: number | null): string | undefined {
		if (value === null) {
			return undefined;
		}
		const max = this.getMaxWorkerLimit();
		if (!Number.isInteger(value) || value < CLOUD_PROJECT_WORKER_LIMIT_MIN) {
			return localize('cloudProjects.settings.workerLimit.invalid', "Enter a whole number of at least 1.");
		}
		if (max !== undefined && value > max) {
			return localize('cloudProjects.settings.workerLimit.tooHigh', "The worker limit can be at most {0}.", max);
		}
		return undefined;
	}

	async setWorkerLimit(value: number | null): Promise<CloudProjectSettingsWriteOutcome> {
		const ready = this._readyData();
		if (!ready) {
			return 'readOnly';
		}
		if (this.validateWorkerLimit(value)) {
			return 'invalid';
		}
		const version = ready.workerLimit.version;
		return this._write(localize('cloudProjects.settings.workerLimit.action', "Changing the worker limit"),
			commandId => this._data.setWorkerLimit(this._options.projectId, value, { commandId, version }));
	}

	/** The most UTF-8 bytes the memory may hold. */
	getMemoryMaxBytes(): number {
		return (this._state.kind === 'ready' ? this._state.data.memory.maxBytes : undefined) ?? CLOUD_PROJECT_MEMORY_DEFAULT_MAX_BYTES;
	}

	/** Returns why the memory is not acceptable, or `undefined` when it is. The limit counts bytes, not characters. */
	validateMemory(memory: string): string | undefined {
		const max = this.getMemoryMaxBytes();
		return getCloudProjectsUtf8ByteLength(memory) > max
			? localize('cloudProjects.settings.memory.tooLong', "The memory can be at most {0} bytes long.", max)
			: undefined;
	}

	/**
	 * Saves the memory. The caller keeps the text on any outcome other than success, so a conflict never loses the
	 * person's edit. Clearing a memory that has content is done only after `confirmClear` says so.
	 */
	async saveMemory(memory: string, confirmClear?: () => Promise<boolean>): Promise<CloudProjectSettingsWriteOutcome> {
		const ready = this._readyData();
		if (!ready) {
			return 'readOnly';
		}
		if (this.validateMemory(memory)) {
			return 'invalid';
		}
		if (memory.trim() === '' && ready.memory.memory.trim() !== '' && !(await confirmClear?.())) {
			return 'cancelled';
		}
		const version = ready.memory.version;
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
		}, { conflictIsStale: true });
	}

	resume(): Promise<CloudProjectSettingsWriteOutcome> {
		if (!this._readyData()) {
			return Promise.resolve('readOnly');
		}
		return this._write(localize('cloudProjects.settings.resume.action', "Resuming the project"), async () => {
			const commandId = this._resumeCommandId ??= createCloudProjectsCommandId();
			try {
				await this._data.resumeProject(this._options.projectId, { commandId });
				this._resumeCommandId = undefined;
				this._stopIncomplete = false;
			} catch (error) {
				// An incomplete resume is resent with the identical request, so its identifier is kept.
				if (!(error instanceof CloudProjectsApiError && (error.outcomeUnknown || error.code === 'project_resume_incomplete'))) {
					this._resumeCommandId = undefined;
				}
				throw error;
			}
		}, { conflictIsStale: true });
	}

	private _setState(state: CloudProjectSettingsState): void {
		this._state = state;
		this._onDidChange.fire();
	}

	private _readyData(): ICloudProjectSettingsData | undefined {
		return this._options.writable && !this._busy && this._state.kind === 'ready' ? this._state.data : undefined;
	}

	private async _write(label: string, perform: (commandId: string) => Promise<void>, options?: ICloudProjectsWriteOptions): Promise<CloudProjectSettingsWriteOutcome> {
		this._busy = true;
		this._onDidChange.fire();
		let result: CloudProjectsWriteResult<void>;
		try {
			result = await runCloudProjectsWrite(this._ui, label, perform, undefined, options);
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
		readonly environments: ICloudProjectsEnvironments | undefined;
	};

export interface ICloudProjectsAccountChange {
	readonly dailyWorkerCap: number;
	readonly needsYouCap: number;
}

/** The account-level settings: the caps on work, whether access is granted, and the environments that are enabled. */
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
		const [settings, grant, environments] = await Promise.allSettled([
			this._data.getAccountSettings(),
			this._data.getUserGrant(),
			this._data.listEnvironments(),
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
		});
	}

	/** Returns why the caps are not acceptable, or `undefined` when they are. */
	validate(change: ICloudProjectsAccountChange): string | undefined {
		if (!Number.isInteger(change.dailyWorkerCap) || change.dailyWorkerCap < 0 || change.dailyWorkerCap > CLOUD_PROJECTS_DAILY_WORKER_CAP_MAX) {
			return localize('cloudProjects.account.dailyWorkerCap.invalid', "The daily worker cap must be a whole number from 0 to {0}.", CLOUD_PROJECTS_DAILY_WORKER_CAP_MAX);
		}
		if (!Number.isInteger(change.needsYouCap) || change.needsYouCap < CLOUD_PROJECTS_NEEDS_YOU_CAP_MIN || change.needsYouCap > CLOUD_PROJECTS_NEEDS_YOU_CAP_MAX) {
			return localize('cloudProjects.account.needsYouCap.invalid', "The limit on items waiting for you must be a whole number from {0} to {1}.", CLOUD_PROJECTS_NEEDS_YOU_CAP_MIN, CLOUD_PROJECTS_NEEDS_YOU_CAP_MAX);
		}
		return undefined;
	}

	/** Saves the caps. The etag that was read goes in the request; if it is stale the settings are re-read and nothing is resent. */
	async update(change: ICloudProjectsAccountChange): Promise<CloudProjectSettingsWriteOutcome> {
		const state = this._state;
		if (!this._writable || this._busy || state.kind !== 'ready') {
			return 'readOnly';
		}
		if (this.validate(change)) {
			return 'invalid';
		}
		const expectedETag = state.settings.etag ?? '';
		return this._write(localize('cloudProjects.account.action', "Saving the account settings"),
			commandId => this._data.setAccountSettings(change, { commandId, expectedETag }));
	}

	/** Returns why the selection is not acceptable, or `undefined` when it is. */
	validateEnabledEnvironments(ids: readonly string[]): string | undefined {
		return ids.length > CLOUD_PROJECTS_MAX_ENABLED_ENVIRONMENTS
			? localize('cloudProjects.account.environments.tooMany', "At most {0} environments can be enabled.", CLOUD_PROJECTS_MAX_ENABLED_ENVIRONMENTS)
			: undefined;
	}

	/** Enables exactly these environments. The generation that was read goes in the request; a changed one is not resent. */
	async setEnabledEnvironments(ids: readonly string[]): Promise<CloudProjectSettingsWriteOutcome> {
		const state = this._state;
		if (!this._writable || this._busy || state.kind !== 'ready' || state.environments?.generation === undefined) {
			return 'readOnly';
		}
		if (this.validateEnabledEnvironments(ids)) {
			return 'invalid';
		}
		const generation = state.environments.generation;
		return this._write(localize('cloudProjects.account.environments.action', "Changing the enabled environments"),
			() => this._data.setEnabledEnvironments(ids, generation));
	}

	private async _write(label: string, perform: (commandId: string) => Promise<void>): Promise<CloudProjectSettingsWriteOutcome> {
		this._busy = true;
		this._onDidChange.fire();
		let result: CloudProjectsWriteResult<void>;
		try {
			result = await runCloudProjectsWrite(this._ui, label, perform, undefined, { conflictIsStale: true });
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
