/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../../nls.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { ICloudProject } from './cloudProjects.js';
import { classifyCloudProjectsError, CloudProjectErrorKind, ICloudProjectsManagement, ICloudProjectWorkerSession } from './cloudProjectsManagement.js';

/** What a refused request says: the text, and the status and code of the answer as small detail text when there is one. */
export function describeCloudProjectsRefusal(state: { readonly status?: number; readonly code?: string }): { readonly text: string; readonly detail?: string } {
	const detail = state.status !== undefined ? (state.code ? localize('cloudProjects.refusal.detailCode', "Status {0}, code {1}", state.status, state.code) : localize('cloudProjects.refusal.detail', "Status {0}", state.status)) : undefined;
	if (state.code === 'person_token_required') {
		return { text: localize('cloudProjects.refusal.personToken', "This can't be done from VS Code with this sign-in yet. Use the web."), detail };
	}
	if (state.status === 401) {
		return { text: localize('cloudProjects.refusal.signInAgain', "Your GitHub sign-in was not accepted. Sign in again, then retry."), detail };
	}
	if (state.status === 403) {
		return { text: localize('cloudProjects.refusal.notAllowed', "This GitHub account or app isn't allowed to use Cloud Projects."), detail };
	}
	return { text: localize('cloudProjects.notAuthorizedOrExpired', "Your sign-in expired or your account isn't authorized for Cloud Projects."), detail };
}

/** What the project tree shows in place of, or above, its projects. */
export type CloudProjectsViewState =
	| { readonly kind: 'loading' }
	| { readonly kind: 'signedOut' }
	/** The account was signed in before but its authorization must be renewed. */
	| { readonly kind: 'reauthorize' }
	/** `status` and `code` are what the service answered, kept so the refusal can be told apart. */
	| { readonly kind: 'notAuthorized'; readonly status?: number; readonly code?: string }
	| { readonly kind: 'error'; readonly message: string }
	| {
		readonly kind: 'ready';
		readonly projects: readonly ICloudProject[];
		readonly shared: readonly ICloudProject[];
		/** Whether the shared projects could not be read, which leaves the rest usable. */
		readonly sharedUnavailable: boolean;
		/** Whether the list of shared projects was cut short, so some may be missing. */
		readonly sharedTruncated: boolean;
		/** Whether the service allows the signed-in user to change projects. */
		readonly writable: boolean;
	};

/** What a project's own state says about how it can be used. */
export const enum CloudProjectCondition {
	Ready = 'ready',
	Stopped = 'stopped',
	CoordinatorPending = 'coordinatorPending',
}

export function getCloudProjectCondition(project: ICloudProject): CloudProjectCondition {
	if (project.status === 'stopped') {
		return CloudProjectCondition.Stopped;
	}
	if (!project.coordinator?.sessionId) {
		return CloudProjectCondition.CoordinatorPending;
	}
	return CloudProjectCondition.Ready;
}

export interface ICloudProjectActionAvailability {
	readonly create: boolean;
	readonly rename: boolean;
	readonly appearance: boolean;
	readonly repositories: boolean;
	readonly stop: boolean;
	readonly settings: boolean;
	readonly delete: boolean;
}

/**
 * Which actions a project offers. When the account can't change projects every write is off except
 * deleting one's own project, which stays available so a project can always be removed. Shared
 * projects are read-only for the person they are shared with.
 */
export function getCloudProjectActionAvailability(writable: boolean, shared: boolean, orchestrator = false): ICloudProjectActionAvailability {
	const canChange = writable && !shared;
	return { create: writable, rename: canChange, appearance: canChange, repositories: canChange, stop: canChange, settings: canChange, delete: !shared && !orchestrator };
}

export interface ICloudProjectDetails {
	readonly workers: readonly ICloudProjectWorkerSession[];
	/** The number of open inbox items, or `undefined` when it could not be read. */
	readonly inboxCount: number | undefined;
	/** Whether the workers could not be read. */
	readonly workersUnavailable: boolean;
	/** Whether the workers read were only part of the list, so the tree shows that more may exist. */
	readonly workersPartial?: boolean;
}

/**
 * Holds what the project tree shows. Loading only lists data over read endpoints, so opening or refreshing
 * the tree never resumes a project's sandbox.
 */
export class CloudProjectsModel extends Disposable {

	private readonly _onDidChange = this._register(new Emitter<void>());
	readonly onDidChange: Event<void> = this._onDidChange.event;

	private _state: CloudProjectsViewState = { kind: 'loading' };
	private _generation = 0;
	private _refreshing = false;
	private _current: Promise<void> | undefined;
	private readonly _projectIdByCoordinator = new Map<string, string>();
	private readonly _activityByCoordinator = new Map<string, string>();

	constructor(private readonly management: () => ICloudProjectsManagement) {
		super();
	}

	get state(): CloudProjectsViewState {
		return this._state;
	}

	get writable(): boolean {
		return this._state.kind === 'ready' && this._state.writable;
	}

	/** What the loaded projects say about the project owning a coordinator session. */
	getCoordinatorInfo(coordinatorSessionId: string): { readonly hold?: { readonly resetAt?: string }; readonly projectStopped?: boolean; readonly projectName?: string } | undefined {
		if (this._state.kind !== 'ready') {
			return undefined;
		}
		const project = [...this._state.projects, ...this._state.shared].find(candidate => candidate.coordinator?.sessionId === coordinatorSessionId);
		return project ? { hold: project.coordinator?.hold, projectStopped: project.status === 'stopped', projectName: project.name } : undefined;
	}

	/**
	 * Whether the coordinator was listed earlier and a successful read no longer lists its project, which means the project was deleted.
	 * A replaced coordinator keeps its project, a failed read says nothing, and a session never listed as a coordinator is never called deleted.
	 */
	isCoordinatorGone(coordinatorSessionId: string): boolean {
		const projectId = this._projectIdByCoordinator.get(coordinatorSessionId);
		return this._state.kind === 'ready' && projectId !== undefined && !this._state.projects.some(project => project.projectId === projectId);
	}

	/** The loaded shared project with this identifier. */
	getSharedProject(projectId: string): ICloudProject | undefined {
		return this._state.kind === 'ready' ? this._state.shared.find(project => project.projectId === projectId) : undefined;
	}

	/** Reloads the index. A slower earlier refresh never replaces the result of a later one. */
	async refresh(options: { readonly showLoading?: boolean; readonly background?: boolean; readonly afterCurrent?: boolean } = {}): Promise<void> {
		if (options.afterCurrent) {
			// The caller needs a read that started after now, so a running one is waited for and not trusted.
			await this._current?.catch(() => undefined);
		} else if (options.background && this._refreshing) {
			// A periodic refresh never overlaps a read that is still running.
			return;
		}
		const generation = ++this._generation;
		this._refreshing = true;
		const read = this._refresh(generation, options.showLoading, options.background === true);
		this._current = read;
		try {
			await read;
		} finally {
			if (generation === this._generation) {
				this._refreshing = false;
				this._current = undefined;
			}
		}
	}

	private async _refresh(generation: number, showLoading: boolean | undefined, background: boolean): Promise<void> {
		if (showLoading) {
			this._setState({ kind: 'loading' });
		}
		const management = this.management();
		const [index, shared, grant] = await Promise.allSettled([management.listProjects(), management.listSharedProjects(), management.getGrantState()]);
		if (generation !== this._generation) {
			return;
		}
		// A grant that is missing or must be renewed explains any failure, and its remedy is the same sign-in.
		if (grant.status === 'fulfilled' && (grant.value === 'none' || grant.value === 'reauthorization_required')) {
			this._setState({ kind: grant.value === 'none' ? 'signedOut' : 'reauthorize' });
			return;
		}
		if (index.status === 'rejected') {
			const errorState = this._toErrorState(index.reason);
			// A background read that fails for a passing reason keeps the list the person already has.
			if (background && this._state.kind === 'ready' && errorState.kind === 'error') {
				return;
			}
			this._setState(errorState);
			return;
		}
		for (const project of index.value.projects) {
			if (project.coordinator?.sessionId) {
				this._projectIdByCoordinator.set(project.coordinator.sessionId, project.projectId);
			}
		}
		this._setState({
			kind: 'ready',
			projects: this._withActivity(index.value.projects),
			shared: shared.status === 'fulfilled' ? shared.value.projects : [],
			sharedUnavailable: shared.status === 'rejected',
			sharedTruncated: shared.status === 'fulfilled' && shared.value.truncated,
			writable: index.value.writable,
		});
		// The list of projects never waits for, or fails with, the times of their coordinators.
		void this._readActivity(generation, management, index.value.projects);
	}

	private async _readActivity(generation: number, management: ICloudProjectsManagement, projects: readonly ICloudProject[]): Promise<void> {
		const coordinators = projects.flatMap(project => project.coordinator?.sessionId && !project.orchestrator ? [project.coordinator.sessionId] : []);
		if (coordinators.length === 0) {
			return;
		}
		let changed = false;
		try {
			for (const [sessionId, time] of await management.getCoordinatorActivity(coordinators)) {
				changed = changed || this._activityByCoordinator.get(sessionId) !== time;
				this._activityByCoordinator.set(sessionId, time);
			}
		} catch {
			return;
		}
		if (changed && generation === this._generation && this._state.kind === 'ready' && !this._store.isDisposed) {
			this._setState({ ...this._state, projects: this._withActivity(this._state.projects) });
		}
	}

	private _withActivity(projects: readonly ICloudProject[]): readonly ICloudProject[] {
		return projects.map(project => {
			const lastActivityAt = project.coordinator?.sessionId ? this._activityByCoordinator.get(project.coordinator.sessionId) : undefined;
			return lastActivityAt ? { ...project, coordinator: { ...project.coordinator, lastActivityAt } } : project;
		});
	}

	/** Reads the children of one project. Each part fails on its own so one failure does not hide the other. */
	async getDetails(project: ICloudProject): Promise<ICloudProjectDetails> {
		const management = this.management();
		const coordinatorSessionId = project.coordinator?.sessionId;
		const [workers, inbox] = await Promise.allSettled([
			coordinatorSessionId ? management.listWorkerSessions(project.projectId, coordinatorSessionId) : Promise.resolve({ workers: [], complete: true }),
			management.getOpenInboxCount(project.projectId),
		]);
		return {
			workers: workers.status === 'fulfilled' ? workers.value.workers : [],
			workersPartial: workers.status === 'fulfilled' && !workers.value.complete,
			workersUnavailable: workers.status === 'rejected',
			inboxCount: inbox.status === 'fulfilled' ? inbox.value : undefined,
		};
	}

	private _toErrorState(error: unknown): CloudProjectsViewState {
		switch (classifyCloudProjectsError(error)) {
			case CloudProjectErrorKind.SignedOut:
				return { kind: 'signedOut' };
			case CloudProjectErrorKind.NotAuthorized:
				return error instanceof CloudProjectsApiError ? { kind: 'notAuthorized', status: error.status, code: error.serverCode } : { kind: 'notAuthorized' };
			default:
				return { kind: 'error', message: error instanceof Error ? error.message : String(error) };
		}
	}

	private _setState(state: CloudProjectsViewState): void {
		this._state = state;
		this._onDidChange.fire();
	}
}

/**
 * Whether opening a project tree row should act. A double-click raises a second open after the first click already opened a
 * section, and a section opened twice closes again, so it is ignored for the rows that open a section.
 */
export function shouldOpenCloudProjectsTreeElement(elementType: string, eventType: string | undefined): boolean {
	return !(eventType === 'dblclick' && (elementType === 'section' || elementType === 'inbox'));
}

/** How long after a section opened from a click a press on the modal's backdrop is taken for the tail of a double-click. */
export const CLOUD_PROJECTS_DOUBLE_CLICK_GUARD_MS = 600;

/**
 * Whether a press is the second click of a double-click on a tree row. The section opens in a modal editor on the first click and
 * its backdrop covers the tree, so the second press lands on the backdrop, which closes the modal again.
 */
export function shouldSwallowCloudProjectsBackdropPress(onBackdrop: boolean, elapsedMs: number): boolean {
	return onBackdrop && elapsedMs >= 0 && elapsedMs < CLOUD_PROJECTS_DOUBLE_CLICK_GUARD_MS;
}
