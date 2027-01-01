/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { createCloudProjectsCommandId } from './cloudProjects.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { isCloudProjectsInboxDeliveryFailed, isCloudProjectsPreconditionFailed, isCloudProjectsSessionEtagConflict } from './cloudProjectsDataModels.js';

/** The result of one user-initiated write, reported to the view so it can alert the user. */
export type CloudProjectsWriteOutcome =
	/** The service applied the change. */
	| { readonly kind: 'done'; /** Something to tell the person about what was done. */ readonly notice?: string }
	/** The service accepted the change but has not applied it yet. */
	| { readonly kind: 'pending' }
	/** The item was released and the answer will not be delivered. */
	| { readonly kind: 'released' }
	/** The service definitely refused; nothing was applied and a new attempt uses a new identifier. */
	| { readonly kind: 'refused'; readonly message: string }
	/** The outcome is not known; repeating the action resends the same request. */
	| { readonly kind: 'unknown' }
	/** The data changed since it was read and was re-read; the user must review and retry. */
	| { readonly kind: 'stale' }
	/** The item was already resolved elsewhere and leaves the list. */
	| { readonly kind: 'alreadyResolved' }
	/** An answer for the item is already being sent. */
	| { readonly kind: 'answering' }
	| { readonly kind: 'failed'; readonly message: string; /** The service's error code, when there was one. */ readonly code?: string };

/**
 * Keeps the identifier of a write whose outcome is unknown so that repeating
 * the identical action resends the identical request, and forgets it after any
 * definite result so that a new attempt gets a new identifier.
 */
export class CloudProjectsPendingWrites {
	private readonly _ids = new Map<string, string>();

	constructor(private readonly _createId: () => string = createCloudProjectsCommandId) { }

	/** @param key Identifies the logical action including its payload, so a changed payload never reuses an identifier. */
	async run<T>(key: string, write: (commandId: string) => Promise<T>): Promise<{ readonly value: T } | { readonly error: unknown }> {
		const commandId = this._ids.get(key) ?? this._createId();
		this._ids.set(key, commandId);
		try {
			const value = await write(commandId);
			this._ids.delete(key);
			return { value };
		} catch (error) {
			if (!(error instanceof TypeError || error instanceof CloudProjectsApiError && error.outcomeUnknown)) {
				this._ids.delete(key);
			}
			return { error };
		}
	}
}

/** The text for a 409 that is not a stale session. The service's own text is not shown. */
export function describeCloudProjectsSessionConflict(code: string): string {
	switch (code) {
		case 'session_archived':
			return localize('cloudProjects.conflict.archived', "This session is archived. Unarchive it first.");
		case 'session_stopped':
			return localize('cloudProjects.conflict.stopped', "This session has stopped and can't take this action.");
		default:
			return localize('cloudProjects.conflict.other', "The service refused this because the item is in a different state now. Refresh and try again.");
	}
}

/** Maps a write failure to the outcome a view presents. */
export function toCloudProjectsWriteOutcome(error: unknown): CloudProjectsWriteOutcome {
	if (isCloudProjectsPreconditionFailed(error) || isCloudProjectsSessionEtagConflict(error)) {
		return { kind: 'stale' };
	}
	if (error instanceof CloudProjectsApiError) {
		if (error.outcomeUnknown) {
			return { kind: 'unknown' };
		}
		if (error.status === 409 && error.code) {
			return { kind: 'failed', code: error.code, message: describeCloudProjectsSessionConflict(error.code) };
		}
		return isCloudProjectsInboxDeliveryFailed(error) ? { kind: 'refused', message: error.message } : { kind: 'failed', message: error.message, code: error.code };
	}
	return error instanceof TypeError ? { kind: 'unknown' } : { kind: 'failed', message: error instanceof Error ? error.message : String(error) };
}

/** Shared base for models that load data, run writes and notify views of changes. */
export abstract class CloudProjectsViewModelBase extends Disposable {
	protected readonly _pendingWrites = new CloudProjectsPendingWrites();
	private readonly _onDidChange = this._register(new Emitter<void>());
	readonly onDidChange: Event<void> = this._onDidChange.event;

	private _loading = false;
	private _loadError: string | undefined;

	get loading(): boolean {
		return this._loading;
	}

	get loadError(): string | undefined {
		return this._loadError;
	}

	protected _fire(): void {
		this._onDidChange.fire();
	}

	protected async _load(load: () => Promise<void>): Promise<void> {
		this._loading = true;
		this._loadError = undefined;
		this._fire();
		try {
			await load();
		} catch (error) {
			this._loadError = error instanceof Error ? error.message : String(error);
		} finally {
			this._loading = false;
			this._fire();
		}
	}
}
