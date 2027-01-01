/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Disposable, IDisposable } from '../../../../../base/common/lifecycle.js';
import { IObservable, observableValue } from '../../../../../base/common/observable.js';
import { IConfigurationService } from '../../../../../platform/configuration/common/configuration.js';
import { InstantiationType, registerSingleton } from '../../../../../platform/instantiation/common/extensions.js';
import { createDecorator } from '../../../../../platform/instantiation/common/instantiation.js';
import { CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { CloudProjectsPolling } from './cloudProjectsPolling.js';

const POLL_INTERVAL_MS = 30_000;
/** The project row and the Inbox tab ask for the same count, so a count this recent is not read again. */
const MAX_AGE_MS = 10_000;

export const ICloudProjectsInboxCountsService = createDecorator<ICloudProjectsInboxCountsService>('cloudProjectsInboxCountsService');

/** How many items wait for the user in each project, for everything that shows that number with flat navigation. */
export interface ICloudProjectsInboxCountsService {
	readonly _serviceBrand: undefined;

	/** The open items by project. A project without an entry has none, or its count couldn't be read. */
	readonly counts: IObservable<ReadonlyMap<string, number>>;

	/** Reads the counts of all projects with one request, unless they were just read or `force` is set. Does nothing without flat navigation. */
	refresh(force?: boolean): Promise<void>;

	/** Reads the counts now and regularly while `element` is visible, until the result is disposed. */
	keepFresh(element: HTMLElement): IDisposable;

	/** Takes over the count that the Inbox of a project just read. */
	report(projectId: string, open: number): void;
}

export class CloudProjectsInboxCountsService extends Disposable implements ICloudProjectsInboxCountsService {
	declare readonly _serviceBrand: undefined;

	private readonly _counts = observableValue<ReadonlyMap<string, number>>(this, new Map());
	readonly counts: IObservable<ReadonlyMap<string, number>> = this._counts;

	private _readAt = 0;
	private _pending: Promise<void> | undefined;
	/** Counts reported while a request was running are newer than its answer. */
	private readonly _reportedWhilePending = new Map<string, number>();

	constructor(
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IConfigurationService private readonly _configurationService: IConfigurationService,
	) {
		super();
		this._register(this._cloudProjectsService.model.onDidChange(() => {
			const { kind } = this._cloudProjectsService.model.state;
			if (kind === 'ready') {
				void this.refresh();
			} else if (kind !== 'loading') {
				this._clear();
			}
		}));
		this._register(this._cloudProjectsService.onDidChangeEnabled(() => this._clear()));
	}

	async refresh(force = false): Promise<void> {
		if (!this._configurationService.getValue<boolean>(CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING) || !this._cloudProjectsService.enabled) {
			return;
		}
		if (!force && !this._pending && Date.now() - this._readAt < MAX_AGE_MS) {
			return;
		}
		await (this._pending ??= this._read().finally(() => this._pending = undefined));
	}

	keepFresh(element: HTMLElement): IDisposable {
		void this.refresh();
		return new CloudProjectsPolling(element, POLL_INTERVAL_MS, () => void this.refresh());
	}

	report(projectId: string, open: number): void {
		if (this._pending) {
			this._reportedWhilePending.set(projectId, open);
		}
		if ((this._counts.get().get(projectId) ?? 0) !== open) {
			this._counts.set(new Map(this._counts.get()).set(projectId, open), undefined);
		}
	}

	private async _read(): Promise<void> {
		this._reportedWhilePending.clear();
		try {
			const { projects } = await this._cloudProjectsService.data.getInboxSummary();
			this._readAt = Date.now();
			this._counts.set(new Map([...projects.map(({ projectId, open }) => [projectId, open] as const), ...this._reportedWhilePending]), undefined);
		} catch {
			// The projects are still useful without counts, and a count that may be outdated is not shown.
			this._clear();
		}
	}

	private _clear(): void {
		this._readAt = 0;
		if (this._counts.get().size) {
			this._counts.set(new Map(), undefined);
		}
	}
}

registerSingleton(ICloudProjectsInboxCountsService, CloudProjectsInboxCountsService, InstantiationType.Delayed);
