/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { ICloudProject } from './cloudProjects.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { ICloudProjectsPage } from './cloudProjectsDataModels.js';
import { ICloudProjectAutomationsProvider } from './cloudProjectsAutomationsClient.js';
import { ICloudProjectAutomation } from './cloudProjectsAutomationsTypes.js';
import { ICloudProjectActivity, mergeCloudProjectActivity } from './cloudProjectsActivity.js';
import { ICloudProjectOverviewProvider } from './cloudProjectsOverviewClient.js';
import { ICloudProjectArtifact, ICloudProjectCapacity, ICloudProjectDigest, ICloudProjectLink, ICloudProjectOutput, ICloudProjectState } from './cloudProjectsOverviewTypes.js';
import { CloudProjectsListStatus, CloudProjectsPagedModel } from './cloudProjectsPagedModel.js';
import { CloudProjectCondition, getCloudProjectCondition } from './cloudProjectsModel.js';
import { ICloudProjectsPageParams } from './cloudProjectsPaths.js';

const pageSize = 25;

/** The automations are read again on a poll at least this often, in milliseconds, when the digest has not changed. */
const automationsRefreshInterval = 2 * 60 * 1000;

/** Polling reads the first page only. It is skipped for a project that is stopped or has no coordinator yet. */
function canPollProject(project: ICloudProject): boolean {
	return getCloudProjectCondition(project) === CloudProjectCondition.Ready;
}

function isUpstreamGatewayMiss(error: unknown): boolean {
	return error instanceof CloudProjectsApiError && error.code === 'upstream_gateway_miss';
}

/** The recent activity of one project, newest first, read a page at a time, with its state, capacity and open inbox count. */
export class CloudProjectsOverviewModel extends CloudProjectsPagedModel<ICloudProjectOutput> {

	private _state: ICloudProjectState | undefined;
	private _capacity: ICloudProjectCapacity | undefined;
	private _digest: ICloudProjectDigest | undefined;
	private _needsYou: number | undefined;
	private _activity: ICloudProjectActivity | undefined;
	private _activityFailed = false;
	private _loadMoreActivityFailed = false;
	private _loadingMoreActivity = false;
	private _automations: readonly ICloudProjectAutomation[] | undefined;
	private _automationsFailed = false;

	constructor(
		private readonly _provider: ICloudProjectOverviewProvider,
		readonly project: ICloudProject,
		private readonly _automationsProvider?: ICloudProjectAutomationsProvider,
	) {
		super();
	}

	/** The automations of the project. `undefined` until read, or when they could not be read. */
	get automations(): readonly ICloudProjectAutomation[] | undefined {
		return this._automations;
	}

	get automationsFailed(): boolean {
		return this._automationsFailed;
	}

	/** The sessions an output shows opened their item, which is what lets the activity say "Opened". */
	get openedBySessionIds(): ReadonlySet<string> {
		return new Set(this.items.flatMap(item => item.sessionId && /^(?:opened|created)$/iu.test(item.action ?? '') ? [item.sessionId] : []));
	}

	private _automationsReadAt = 0;
	private _loaded = false;
	private _looked = false;
	private _markedLooked = false;

	/** Reads only the automations again, for the retry beside their error. */
	async retryAutomations(): Promise<void> {
		await this._readAutomations();
		this._fireChange();
	}

	/** Reads the automations of the project. A failure keeps what was read before. */
	private async _readAutomations(): Promise<void> {
		const provider = this._automationsProvider;
		if (!provider) {
			return;
		}
		try {
			// Without the project's own list, every automation of its repositories would look like the project's.
			const [list, selection] = await Promise.all([
				provider.listAutomations(this.project.repositories.repositories.map(repository => repository.repositoryId)),
				provider.getProjectSelection?.(this.project.projectId),
			]);
			this._automationsReadAt = Date.now();
			const members = selection?.members;
			this._automations = members ? list.automations.filter(automation => members.has(`${automation.repositoryId}/${automation.automationId}`)) : list.automations;
			this._automationsFailed = false;
		} catch {
			this._automationsFailed = this._automations === undefined;
		}
	}

	/** What the service says about the project. `undefined` until read, or when it could not be read. */
	get state(): ICloudProjectState | undefined {
		return this._state;
	}

	get capacity(): ICloudProjectCapacity | undefined {
		return this._capacity;
	}

	/** The fingerprint of the last digest. A different one means the project changed. */
	get digest(): ICloudProjectDigest | undefined {
		return this._digest;
	}

	/** The sessions of the project. `undefined` until read. */
	get activity(): ICloudProjectActivity | undefined {
		return this._activity;
	}

	/** Whether the activity could not be read and nothing was shown for it before. */
	get activityFailed(): boolean {
		return this._activityFailed;
	}

	/** Whether the last Load More of the activity failed. It is offered again as a retry. */
	get loadMoreActivityFailed(): boolean {
		return this._loadMoreActivityFailed;
	}

	get loadingMoreActivity(): boolean {
		return this._loadingMoreActivity;
	}

	/** Reads the first page. Pages loaded with Load More are kept below it, so a poll never makes the list shrink. */
	private _readActivity(keepLoaded: boolean): Promise<void> {
		return this._provider.getActivity(this.project.projectId).then(value => {
			const current = this._activity;
			this._activity = keepLoaded && current && current.sessions.length > value.sessions.length
				? { ...mergeCloudProjectActivity(value, current), nextCursor: current.nextCursor, partial: value.partial, queued: value.queued, observedAt: value.observedAt }
				: value;
			this._activityFailed = false;
		}, () => {
			this._activityFailed = this._activity === undefined;
		});
	}

	/** Reads the next page of the activity and keeps what was read. A failure leaves the activity as it was. */
	async loadMoreActivity(): Promise<void> {
		const cursor = this._activity?.nextCursor;
		if (!cursor || this._loadingMoreActivity) {
			return;
		}
		this._loadingMoreActivity = true;
		this._loadMoreActivityFailed = false;
		this._fireChange();
		try {
			this._activity = mergeCloudProjectActivity(this._activity, await this._provider.getActivity(this.project.projectId, { cursor }));
		} catch {
			// Keep what is shown. Load More is offered again as a retry.
			this._loadMoreActivityFailed = true;
		}
		this._loadingMoreActivity = false;
		this._fireChange();
	}

	/** The number of inbox items waiting for the user, or `undefined` when unknown. */
	get needsYou(): number | undefined {
		return this._needsYou;
	}

	/** Whether the project is stopped or its coordinator has not started. Both are shown above the activity. */
	get condition(): CloudProjectCondition {
		return getCloudProjectCondition(this.project);
	}

	/** The issues and pull requests the loaded activity links to, each listed once. */
	get linkedItems(): readonly ICloudProjectLink[] {
		const byUrl = new Map<string, ICloudProjectLink>();
		for (const row of this.items) {
			for (const link of row.links) {
				if (!byUrl.has(link.url)) {
					byUrl.set(link.url, link);
				}
			}
		}
		return [...byUrl.values()];
	}

	override async refresh(): Promise<void> {
		// The summaries are read beside the list. A failure of one leaves it unknown and never fails the list.
		const summaries = Promise.all([
			this._provider.getState(this.project.projectId).then(value => this._state = value, () => undefined),
			this._provider.getCapacity(this.project.projectId).then(value => this._capacity = value, () => undefined),
			this._provider.getDigest(this.project.projectId).then(value => this._digest = value, () => undefined),
			this._provider.getNeedsYouCount(this.project.projectId).then(value => this._needsYou = value, () => undefined),
			this._readActivity(false),
			this._readAutomations(),
		]);
		await super.refresh();
		await summaries;
		this._fireChange();
		this._loaded ||= this.status === CloudProjectsListStatus.Ready;
		this._markLooked();
	}

	/** Records that the user opened the overview, as opposed to it being restored. Sent once, after the overview was read. */
	look(): void {
		this._looked = true;
		this._markLooked();
	}

	private _markLooked(): void {
		if (this._looked && this._loaded && !this._markedLooked) {
			// The write never resumes a sandbox, and failing is harmless.
			this._markedLooked = true;
			this._provider.markLooked(this.project.projectId).catch(() => undefined);
		}
	}

	protected override get _canPoll(): boolean {
		return super._canPoll && canPollProject(this.project);
	}

	/**
	 * Refreshes the summaries, which can change on their own, and reads the list again only when the digest differs from the last one.
	 * The new digest is kept only once that read succeeded, so a failed read is tried again on the next poll.
	 */
	override async poll(): Promise<boolean> {
		if (!this._canPoll) {
			return false;
		}
		const id = this.project.projectId;
		const before = this._visibleSignature();
		const [digest] = await Promise.all([
			this._provider.getDigest(id).catch(() => undefined),
			this._provider.getState(id).then(value => this._state = value, () => undefined),
			this._provider.getCapacity(id).then(value => this._capacity = value, () => undefined),
			this._provider.getNeedsYouCount(id).then(value => this._needsYou = value, () => undefined),
			this._loadingMoreActivity ? undefined : this._readActivity(true),
		]);
		let read = false;
		const changed = !digest || digest.fingerprint !== this._digest?.fingerprint;
		if (changed || Date.now() - this._automationsReadAt >= automationsRefreshInterval) {
			await this._readAutomations();
		}
		if (changed) {
			read = await super.poll();
			if (read && digest) {
				this._digest = digest;
			}
		}
		// Every change rebuilds the view, so a poll that found nothing new says nothing.
		if (this._visibleSignature() !== before) {
			this._fireChange();
		}
		return read;
	}

	private _visibleSignature(): string {
		// The time of the observation moves on every read, so it is not part of what is visible.
		const activity = this._activity && { ...this._activity, observedAt: undefined };
		return JSON.stringify([this._state, this._capacity, this._needsYou, activity, this._automations, this.items.map(item => [item.id, item.text, item.action, item.createdAt, item.links])]);
	}

	protected _fetch(page: ICloudProjectsPageParams): Promise<ICloudProjectsPage<ICloudProjectOutput>> {
		return this._provider.listOutputs(this.project.projectId, { limit: pageSize, cursor: page.cursor }).then(result => ({ ...result, items: result.items.map(output => this._resolveRepository(output)) }));
	}

	/** The service sends the id of the repository; its name comes from the repositories of the project. */
	private _resolveRepository(output: ICloudProjectOutput): ICloudProjectOutput {
		if (output.repository || !output.repositoryId) {
			return output;
		}
		const repository = this.project.repositories.repositories.find(candidate => candidate.repositoryId === output.repositoryId)?.fullName;
		return repository ? { ...output, repository, links: output.links.map(link => ({ ...link, repository: link.repository ?? repository })) } : output;
	}

	protected _key(item: ICloudProjectOutput): string {
		return item.id;
	}
}

/** The artifacts of one project. */
export class CloudProjectsLibraryModel extends CloudProjectsPagedModel<ICloudProjectArtifact> {

	constructor(
		private readonly _provider: ICloudProjectOverviewProvider,
		readonly project: ICloudProject,
	) {
		super();
	}

	protected override get _canPoll(): boolean {
		return super._canPoll && canPollProject(this.project);
	}

	protected override _toStatus(error: unknown): CloudProjectsListStatus {
		return isUpstreamGatewayMiss(error) ? CloudProjectsListStatus.Unavailable : super._toStatus(error);
	}

	/** A single miss is retried once. A second one in a row means the library is unavailable. */
	protected async _fetch(page: ICloudProjectsPageParams): Promise<ICloudProjectsPage<ICloudProjectArtifact>> {
		const read = () => this._provider.listArtifacts(this.project.projectId, { limit: pageSize, cursor: page.cursor });
		try {
			return await read();
		} catch (error) {
			if (!isUpstreamGatewayMiss(error)) {
				throw error;
			}
			return read();
		}
	}

	protected _key(item: ICloudProjectArtifact): string {
		return `${item.tag}/${item.name}`;
	}
}
