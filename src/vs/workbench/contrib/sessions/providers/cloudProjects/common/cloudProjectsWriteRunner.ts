/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { createCloudProjectsCommandId } from './cloudProjects.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { classifyCloudProjectsError, CloudProjectErrorKind } from './cloudProjectsManagement.js';

/** How a write reaches the user. */
export interface ICloudProjectsWriteUi {
	/** Asks whether to send the same command again; resolves `false` when the user would rather check first. */
	confirmRetryAfterUnknownOutcome(actionLabel: string): Promise<boolean>;
	showError(message: string): void;
}

export const enum CloudProjectsWriteStatus {
	Succeeded = 'succeeded',
	/** The state changed since it was read. The write was not sent again; the caller re-reads and lets the user decide. */
	Conflict = 'conflict',
	/** The project no longer exists or the user no longer has access to it. */
	Gone = 'gone',
	/** The service did not accept the write. */
	Failed = 'failed',
	/** The service may or may not have applied the write, and the user chose not to retry. */
	Unknown = 'unknown',
}

export interface ICloudProjectsWriteOptions {
	/** Treats a 409 response as the data having changed since it was read, like a failed precondition. */
	readonly conflictIsStale?: boolean;
}

export type CloudProjectsWriteResult<T> =
	| { readonly status: CloudProjectsWriteStatus.Succeeded; readonly value: T }
	| { readonly status: Exclude<CloudProjectsWriteStatus, CloudProjectsWriteStatus.Succeeded> };

/**
 * Runs one user command as a write. The command identifier is created once, so every retry after an unknown outcome
 * sends the identical command, which the service applies at most once. A write that failed with a known outcome is
 * never sent again.
 */
export async function runCloudProjectsWrite<T>(
	ui: ICloudProjectsWriteUi,
	actionLabel: string,
	perform: (commandId: string) => Promise<T>,
	/** Pass the same identifier again to repeat a command that was not confirmed, otherwise a new one is made. */
	commandId: string = createCloudProjectsCommandId(),
	options: ICloudProjectsWriteOptions = {},
): Promise<CloudProjectsWriteResult<T>> {
	for (; ;) {
		try {
			return { status: CloudProjectsWriteStatus.Succeeded, value: await perform(commandId) };
		} catch (error) {
			if (error instanceof CloudProjectsApiError && error.code === 'settings_raise_requires_person') {
				ui.showError(localize('cloudProjects.write.raiseRequiresPerson', "{0} was not applied. A repository cannot be set above the level of the project; raise the level of the project first.", actionLabel));
				return { status: CloudProjectsWriteStatus.Failed };
			}
			if (error instanceof CloudProjectsApiError && error.code === 'project_repository_not_connected') {
				ui.showError(error.status === 409
					? localize('cloudProjects.write.repositoryConnectFailed', "{0} was not applied. Connecting the repository failed. Try again.", actionLabel)
					: localize('cloudProjects.write.repositoryNotReadable', "{0} was not applied. Your GitHub access can't read the repository, so nothing changed.", actionLabel));
				return { status: CloudProjectsWriteStatus.Failed };
			}
			const stale = options.conflictIsStale && error instanceof CloudProjectsApiError && error.status === 409;
			switch (stale ? CloudProjectErrorKind.PreconditionFailed : classifyCloudProjectsError(error)) {
				case CloudProjectErrorKind.OutcomeUnknown:
					if (await ui.confirmRetryAfterUnknownOutcome(actionLabel)) {
						continue;
					}
					ui.showError(localize('cloudProjects.write.unconfirmed', "Cloud Projects couldn't confirm the change. Try again to check."));
					return { status: CloudProjectsWriteStatus.Unknown };
				case CloudProjectErrorKind.PreconditionFailed:
					ui.showError(localize('cloudProjects.write.conflict', "Changed elsewhere. Showing the latest; try again."));
					return { status: CloudProjectsWriteStatus.Conflict };
				case CloudProjectErrorKind.NotFound:
					ui.showError(localize('cloudProjects.write.gone', "{0} was not applied. The project was deleted or you no longer have access to it.", actionLabel));
					return { status: CloudProjectsWriteStatus.Gone };
				default:
					ui.showError(localize('cloudProjects.write.failed', "{0} failed: {1}", actionLabel, error instanceof Error ? error.message : String(error)));
					return { status: CloudProjectsWriteStatus.Failed };
			}
		}
	}
}
