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
	ICloudProjectRunning,
	ICloudProjectSettings,
	ICloudProjectsAccountSettings,
	ICloudProjectsUserGrant,
	ICloudProjectWorkerLimit,
} from './cloudProjectsDataModels.js';
import { getCloudProjectPairedFactoryAutonomy, isCloudProjectAutonomyAllowedFor } from './cloudProjectsAutonomy.js';
import { classifyCloudProjectsError, CloudProjectErrorKind } from './cloudProjectsManagement.js';
import { CloudProjectsWriteResult, CloudProjectsWriteStatus, ICloudProjectsWriteOptions, ICloudProjectsWriteUi, runCloudProjectsWrite } from './cloudProjectsWriteRunner.js';

/** The most UTF-8 bytes a memory holds when the service does not say. */
export const CLOUD_PROJECT_MEMORY_DEFAULT_MAX_BYTES = 8192;

/** The number of UTF-8 bytes of a text, which is what the memory limit counts. */
export function getCloudProjectsUtf8ByteLength(value: string): number {
	return VSBuffer.fromString(value).byteLength;
}

export const CLOUD_PROJECT_WORKER_LIMIT_MIN = 1;

/** Whether an etag can be sent back as it was read: visible characters only, since it travels in a header. */
export function isValidCloudProjectsEtag(etag: string | undefined): etag is string {
	return !!etag && /^[\x20-\x7E]+$/.test(etag);
}

/** What the view says about why a project cannot be changed. The reason is a sentence or an open set of codes. */
export function describeCloudProjectReadOnlyReason(reason: string): string {
	if (reason.includes(' ')) {
		return reason;
	}
	return reason === 'owner_settings_compatibility_required'
		? localize('cloudProjects.settings.readOnlyReason.upgrade', "Cloud Projects can't change this until its storage is upgraded.")
		: localize('cloudProjects.settings.readOnlyReason.other', "Cloud Projects doesn't accept changes to this right now.");
}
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
	/** Undefined when the service does not offer a memory for the project. */
	readonly memory: ICloudProjectMemory | undefined;
	/** True when the memory could not be read: it is not offered for editing, and saving is refused, until a reload succeeds. */
	readonly memoryReadFailed: boolean;
	/** True when the session limit could not be read: it is not shown as "no limit", and changing it is refused. */
	readonly workerLimitReadFailed: boolean;
	readonly running: ICloudProjectRunning | undefined;
	readonly stopped: boolean;
	/** True when the last stop request could not be confirmed as complete; stopping again resends it. */
	readonly stopIncomplete: boolean;
	/** True when the last stop could not check every session, so some may still be running. */
	readonly stopUnchecked: boolean;
}

export type CloudProjectSettingsState =
	| { readonly kind: 'loading' }
	| CloudProjectsSettingsFailure
	| { readonly kind: 'ready'; readonly data: ICloudProjectSettingsData };

export interface ICloudProjectSettingsModelOptions {
	readonly projectId: string;
	/** Whether the project can be changed at all: false for shared projects and read-only accounts. */
	readonly writable: boolean;
	/** The coordinator session; the workers route may not list it, so a stop cancels its turn separately. */
	readonly coordinatorSessionId?: string;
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
	private _stopUnchecked = false;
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
		const [settings, workerLimit, memory, stop, running] = await Promise.allSettled([
			this._data.getProjectSettings(projectId),
			this._data.getWorkerLimit(projectId),
			this._readMemory(projectId),
			this._data.getStopState(projectId),
			this._data.getRunning(projectId),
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
				workerLimitReadFailed: workerLimit.status === 'rejected',
				memory: memory.status === 'fulfilled' ? memory.value : undefined,
				memoryReadFailed: memory.status === 'rejected',
				running: running.status === 'fulfilled' ? running.value : undefined,
				stopped: stop.status === 'fulfilled' ? stop.value.stopped : summary.stopped,
				stopIncomplete: this._stopIncomplete,
				stopUnchecked: this._stopUnchecked,
			},
		});
	}

	/** Reads the memory. Not found twice in a row means the service does not offer one for the project. */
	private async _readMemory(projectId: string): Promise<ICloudProjectMemory | undefined> {
		for (let attempt = 0; ; attempt++) {
			try {
				return await this._data.getMemory(projectId);
			} catch (error) {
				if (!(error instanceof CloudProjectsApiError && error.status === 404)) {
					throw error;
				}
				if (attempt >= 1) {
					return undefined;
				}
			}
		}
	}

	/** Why the project cannot be changed, if the service says. */
	get readOnlyReason(): string | undefined {
		const reason = this._state.kind === 'ready' ? this._state.data.settings.readOnlyReason : undefined;
		return reason ? describeCloudProjectReadOnlyReason(reason) : undefined;
	}

	/** Chooses a level. When the service reports the automation-change value, the value that goes with the level is sent too. */
	setLevel(level: string): Promise<CloudProjectSettingsWriteOutcome> {
		const settings = this._state.kind === 'ready' ? this._state.data.settings : undefined;
		const reportsFactory = settings?.effectiveFactoryAutonomy !== undefined || settings?.factoryAutonomy !== undefined;
		return this.setProjectAutonomy({ autonomy: level, ...(reportsFactory ? { factoryAutonomy: getCloudProjectPairedFactoryAutonomy(level) } : {}) });
	}

	/** Chooses how far sessions may change automations; the current level is sent along with it. */
	setFactoryLevel(factory: string | null): Promise<CloudProjectSettingsWriteOutcome> {
		const settings = this._state.kind === 'ready' ? this._state.data.settings : undefined;
		return this.setProjectAutonomy({ autonomy: settings?.autonomy ?? settings?.effectiveAutonomy ?? null, factoryAutonomy: factory });
	}

	/** Sets how much the coordinator may do on its own in the project. `null` clears the level. */
	setProjectAutonomy(change: ICloudProjectsAutonomyChange & { readonly autonomy: string | null }): Promise<CloudProjectSettingsWriteOutcome> {
		const ready = this._readyData();
		if (!ready) {
			return Promise.resolve('readOnly');
		}
		const version = this._autonomyVersion(ready.settings.autonomy !== undefined || ready.settings.factoryAutonomy !== undefined, ready.settings.version);
		if (version === false) {
			return Promise.resolve('readOnly');
		}
		return this._write(localize('cloudProjects.settings.projectAutonomy.action', "Changing the autonomy of the project"),
			commandId => this._data.setProjectAutonomy(this._options.projectId, change, { commandId, version }));
	}

	/** Sets how much the coordinator may do on its own in one repository. Only offered when the service lists the repositories. */
	setRepositoryAutonomy(repositoryId: string, change: ICloudProjectsAutonomyChange): Promise<CloudProjectSettingsWriteOutcome> {
		const ready = this._readyData();
		const repository = ready?.settings.repositories?.find(candidate => candidate.repositoryId === repositoryId);
		const version = repository && this._autonomyVersion(repository.autonomy !== undefined || repository.factoryAutonomy !== undefined, repository.etag);
		if (!ready || !repository || version === false) {
			return Promise.resolve('readOnly');
		}
		// A repository can use a lower level than the project, never a higher one.
		if (change.autonomy && !isCloudProjectAutonomyAllowedFor(change.autonomy, ready.settings.effectiveAutonomy ?? ready.settings.autonomy)) {
			return Promise.resolve('invalid');
		}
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
			return localize('cloudProjects.settings.workerLimit.invalid', "The session limit must be a whole number of at least 1.");
		}
		if (max !== undefined && value > max) {
			return localize('cloudProjects.settings.workerLimit.tooHigh', "The session limit can be at most {0}.", max);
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
		if (ready.workerLimitReadFailed || !this._etagUsable(ready.workerLimit.workerLimit !== undefined, version)) {
			return 'readOnly';
		}
		return this._write(localize('cloudProjects.settings.workerLimit.action', "Changing the session limit"),
			commandId => this._data.setWorkerLimit(this._options.projectId, value, { commandId, version }));
	}

	/** The most UTF-8 bytes the memory may hold. */
	getMemoryMaxBytes(): number {
		return (this._state.kind === 'ready' ? this._state.data.memory?.maxBytes : undefined) ?? CLOUD_PROJECT_MEMORY_DEFAULT_MAX_BYTES;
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
		if (!ready?.memory || ready.memoryReadFailed || !this._etagUsable(ready.memory.memory !== '', ready.memory.version)) {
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
			// A stopped project holds every command except cancel, so nothing restarts between the stop and the cancels.
			const commandId = this._stopCommandId ??= createCloudProjectsCommandId();
			let stopError: unknown;
			try {
				await this._data.stopProject(projectId, { commandId });
				this._stopCommandId = undefined;
				this._stopIncomplete = false;
			} catch (error) {
				if (error instanceof CloudProjectsApiError && error.code === 'project_stop_incomplete') {
					this._stopIncomplete = true;
				} else if (error instanceof CloudProjectsApiError && error.outcomeUnknown) {
					this._stopIncomplete = true;
				} else {
					// A definite refusal: nothing is stopped, so nothing is cancelled.
					this._stopCommandId = undefined;
					throw error;
				}
				stopError = error;
			}
			this._stopUnchecked = !await this._cancelRunningTurns(projectId);
			if (stopError) {
				throw stopError;
			}
		}, { conflictIsStale: true });
	}

	/**
	 * Cancels the running turn of the coordinator and of every listed worker. A session's turn is read by
	 * session id, so a worker that does not report its active turn is not taken for idle. Returns false when
	 * the list was partial or a session could not be checked or cancelled. A running turn's work may continue briefly after its cancel.
	 */
	private async _cancelRunningTurns(projectId: string): Promise<boolean> {
		let checked = true;
		const sessionIds = new Set<string>();
		if (this._options.coordinatorSessionId) {
			sessionIds.add(this._options.coordinatorSessionId);
		}
		try {
			const list = await this._data.listProjectWorkers({ projectId });
			checked = list.complete;
			for (const worker of list.workers) {
				if (!worker.archived) {
					sessionIds.add(worker.sessionId);
				}
			}
		} catch {
			checked = false;
		}
		for (const sessionId of sessionIds) {
			try {
				await this._data.cancelSession(sessionId);
			} catch {
				checked = false;
			}
		}
		return checked;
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
		return this._options.writable && !this._busy && this._state.kind === 'ready' && !this._state.data.settings.readOnlyReason ? this._state.data : undefined;
	}

	/**
	 * The etag to send with an autonomy change, `undefined` for none, or `false` when the change must not be sent. A saved value needs
	 * a usable etag. Defaults that were never overridden have an empty or absent etag and are written without one; an etag that is
	 * present but cannot be sent is refused either way.
	 */
	private _autonomyVersion(saved: boolean, etag: string | undefined): string | undefined | false {
		if (isValidCloudProjectsEtag(etag)) {
			return etag;
		}
		return !saved && !etag ? undefined : false;
	}

	/** A value that is already saved is only replaced against its etag, so it needs one that can be sent back. */
	private _etagUsable(alreadySaved: boolean, etag: string | undefined): boolean {
		return !alreadySaved || isValidCloudProjectsEtag(etag);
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
	/** The stored daily cap is sent back unchanged when this is left out. */
	readonly dailyWorkerCap?: number;
	readonly needsYouCap: number;
}

/** The kinds of environment that are shown. Others stay enabled when they were, but are not offered. */
const SHOWN_ENVIRONMENT_KINDS: readonly string[] = ['user-local', 'user-codespace'];

export function isShownCloudProjectsEnvironmentKind(kind: string | undefined): boolean {
	return kind !== undefined && SHOWN_ENVIRONMENT_KINDS.includes(kind);
}

/** The account-level settings: the caps on work, whether access is granted, and the environments that are enabled. */
export class CloudProjectsAccountSettingsModel extends Disposable {

	private readonly _onDidChange = this._register(new Emitter<void>());
	readonly onDidChange: Event<void> = this._onDidChange.event;

	private _state: CloudProjectsAccountState = { kind: 'loading' };
	private _generation = 0;
	private _busy = false;
	private _ineligibleRefused = false;
	private _generationChanged = false;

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
		const dailyWorkerCap = change.dailyWorkerCap ?? (this._state.kind === 'ready' ? this._state.settings.dailyWorkerCap : undefined);
		if (dailyWorkerCap === undefined || !Number.isInteger(dailyWorkerCap) || dailyWorkerCap < 0 || dailyWorkerCap > CLOUD_PROJECTS_DAILY_WORKER_CAP_MAX) {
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
		if (!this._writable || this._busy || state.kind !== 'ready' || state.settings.status !== 'ready' || state.settings.etag === undefined || state.settings.dailyWorkerCap === undefined) {
			return 'readOnly';
		}
		if (this.validate(change)) {
			return 'invalid';
		}
		const expectedETag = state.settings.etag;
		// The stored values go back unchanged so that a save cannot clear them.
		const update = { dailyWorkerCap: change.dailyWorkerCap ?? state.settings.dailyWorkerCap, needsYouCap: change.needsYouCap, autonomy: state.settings.autonomy };
		return this._write(localize('cloudProjects.account.action', "Saving the account settings"),
			commandId => this._data.setAccountSettings(update, { commandId, expectedETag }));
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
		// Environments of a kind that is not shown stay enabled, unless the service refused them.
		const hidden = this._ineligibleRefused ? [] : state.environments.environments.filter(environment => environment.enabled && !isShownCloudProjectsEnvironmentKind(environment.kind)).map(environment => environment.environmentId);
		const all = [...new Set([...ids, ...hidden])];
		if (this.validateEnabledEnvironments(all)) {
			return 'invalid';
		}
		this._ineligibleRefused = false;
		const outcome = await this._write(localize('cloudProjects.account.environments.action', "Changing the enabled environments"), async () => {
			try {
				await this._data.setEnabledEnvironments(all, generation);
			} catch (error) {
				if (error instanceof CloudProjectsApiError && error.code === 'environment_not_eligible') {
					this._ineligibleRefused = true;
				}
				throw error;
			}
		}, false);
		const after = this._state.kind === 'ready' ? this._state.environments?.generation : undefined;
		this._generationChanged = outcome === 'unknown' && after !== undefined && after !== generation;
		return outcome;
	}

	/** True after the service refused the selection because an environment is not eligible; saving again leaves those out. */
	get ineligibleRefused(): boolean {
		return this._ineligibleRefused;
	}

	/** True when an unconfirmed save was followed by a different selection; the person decides whether to adopt it. */
	get generationChanged(): boolean {
		return this._generationChanged;
	}

	acknowledgeGenerationChange(): void {
		this._generationChanged = false;
		this._onDidChange.fire();
	}

	private async _write(label: string, perform: (commandId: string) => Promise<void>, askToResend = true): Promise<CloudProjectSettingsWriteOutcome> {
		this._busy = true;
		this._onDidChange.fire();
		let result: CloudProjectsWriteResult<void>;
		// A write without a command identifier is sent once, so after a lost answer the person is never offered a blind resend; the re-read below shows what the service has.
		const ui: ICloudProjectsWriteUi = askToResend ? this._ui : { showError: message => this._ui.showError(message), confirmRetryAfterUnknownOutcome: async () => false };
		try {
			result = await runCloudProjectsWrite(ui, label, perform, undefined, { conflictIsStale: true });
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
