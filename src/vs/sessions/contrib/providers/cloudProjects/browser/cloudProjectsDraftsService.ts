/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { InstantiationType, registerSingleton } from '../../../../../platform/instantiation/common/extensions.js';
import { createDecorator } from '../../../../../platform/instantiation/common/instantiation.js';

export const ICloudProjectsDraftsService = createDecorator<ICloudProjectsDraftsService>('cloudProjectsDraftsService');

/** Text typed into a page that was not sent or saved yet, with the version of what it was typed for. */
export interface ICloudProjectDraft<T> {
	/** Identifies the state of the item the draft was typed for. A draft is only brought back while the item still has it. */
	readonly version: string;
	readonly value: T;
}

/**
 * Keeps what was typed into the pages of a project while their tabs are closed, such as when another chat is shown.
 * Drafts live in memory only: they are never written to storage, and they end with the window. Secrets must not be put here.
 */
export interface ICloudProjectsDraftsService {
	readonly _serviceBrand: undefined;

	/** The draft of one item of a page, if any. */
	get<T>(projectId: string, page: string, itemId: string): ICloudProjectDraft<T> | undefined;
	set<T>(projectId: string, page: string, itemId: string, draft: ICloudProjectDraft<T>): void;
	delete(projectId: string, page: string, itemId: string): void;
	/** Drops the drafts of every project that is not listed. */
	retainProjects(projectIds: ReadonlySet<string>): void;
	clear(): void;
}

export class CloudProjectsDraftsService implements ICloudProjectsDraftsService {
	declare readonly _serviceBrand: undefined;

	private readonly _projects = new Map<string, Map<string, ICloudProjectDraft<unknown>>>();

	get<T>(projectId: string, page: string, itemId: string): ICloudProjectDraft<T> | undefined {
		return this._projects.get(projectId)?.get(this._key(page, itemId)) as ICloudProjectDraft<T> | undefined;
	}

	set<T>(projectId: string, page: string, itemId: string, draft: ICloudProjectDraft<T>): void {
		let drafts = this._projects.get(projectId);
		if (!drafts) {
			drafts = new Map();
			this._projects.set(projectId, drafts);
		}
		drafts.set(this._key(page, itemId), draft);
	}

	delete(projectId: string, page: string, itemId: string): void {
		const drafts = this._projects.get(projectId);
		drafts?.delete(this._key(page, itemId));
		if (drafts?.size === 0) {
			this._projects.delete(projectId);
		}
	}

	retainProjects(projectIds: ReadonlySet<string>): void {
		for (const projectId of [...this._projects.keys()]) {
			if (!projectIds.has(projectId)) {
				this._projects.delete(projectId);
			}
		}
	}

	clear(): void {
		this._projects.clear();
	}

	private _key(page: string, itemId: string): string {
		return JSON.stringify([page, itemId]);
	}
}

registerSingleton(ICloudProjectsDraftsService, CloudProjectsDraftsService, InstantiationType.Delayed);
