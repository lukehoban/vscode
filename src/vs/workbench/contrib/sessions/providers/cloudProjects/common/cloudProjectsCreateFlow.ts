/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { createCloudProjectsCommandId } from './cloudProjects.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { buildCloudProjectCreateRequest, ICloudProjectCreateRequest } from './cloudProjectsManagement.js';

/** What a person asked for when creating a project. */
export interface ICloudProjectCreateInput {
	readonly name: string;
	readonly repositoryIds: readonly string[];
	/** The first message for the coordinator, if the person wrote one. */
	readonly firstMessage?: string;
	/** The level the person chose. It is sent with the creation and checked afterwards, because the service may ignore it there. */
	readonly autonomy?: string;
}

/**
 * A creation in progress. It is saved before the first request, together with one command identifier for
 * each step and the exact creation body, so that a step that failed or whose outcome is unknown is retried
 * with its own identifier and bytes instead of starting over and creating a second project.
 */
export interface ICloudProjectCreatePlan extends ICloudProjectCreateInput {
	readonly createCommandId: string;
	/** Replaced by a new identifier when the service stores a refusal of the message, which a retry of the same identifier would only repeat. */
	readonly sendCommandId: string;
	readonly autonomyCommandId: string;
	/** The body sent by the creation step, fixed when the plan is made. */
	readonly createRequest: ICloudProjectCreateRequest;
	readonly projectId?: string;
	readonly coordinatorSessionId?: string;
	/** Set before the first message is sent, so a lost answer is looked up instead of sending it again. */
	readonly messageAttempted?: boolean;
	readonly messageSent?: boolean;
	readonly autonomySet?: boolean;
}

export interface ICloudProjectCreateStorage {
	load(): ICloudProjectCreatePlan | undefined;
	save(plan: ICloudProjectCreatePlan | undefined): void;
}

export interface ICloudProjectCreateSteps {
	/** Creates the project with the plan's request and returns its identifier and, once it exists, its coordinator session. */
	create(request: ICloudProjectCreateRequest): Promise<{ readonly projectId: string; readonly coordinatorSessionId?: string }>;
	/** Reads the coordinator session of a project that was created without one. */
	getCoordinatorSessionId(projectId: string): Promise<string | undefined>;
	sendFirstMessage(coordinatorSessionId: string, commandId: string, text: string): Promise<void>;
	/**
	 * Whether the service stored the command: `true` when accepted, `false` when it never stored it (so the same
	 * identifier can be sent again), `'rejected'` when it stored a refusal (so only a new identifier can be tried),
	 * `undefined` when that can't be told.
	 */
	wasCommandAccepted(commandId: string): Promise<boolean | 'rejected' | undefined>;
	ensureAutonomy(projectId: string, autonomy: string, commandId: string): Promise<void>;
}

export type CloudProjectCreateStep = 'create' | 'autonomy' | 'send';

export type CloudProjectCreateOutcome =
	| { readonly kind: 'done'; readonly projectId: string }
	/** The project exists but its coordinator does not yet, so the first message waits. */
	| { readonly kind: 'waitingForCoordinator'; readonly projectId: string }
	/** A step failed. The plan is kept; running again continues at that step. */
	| { readonly kind: 'failed'; readonly step: CloudProjectCreateStep; readonly error: unknown; readonly projectId: string | undefined };

export function createCloudProjectCreatePlan(input: ICloudProjectCreateInput): ICloudProjectCreatePlan {
	const createCommandId = createCloudProjectsCommandId();
	return {
		...input,
		createCommandId,
		sendCommandId: createCloudProjectsCommandId(),
		autonomyCommandId: createCloudProjectsCommandId(),
		createRequest: buildCloudProjectCreateRequest({ commandId: createCommandId, name: input.name, repositoryIds: input.repositoryIds, autonomy: input.autonomy }),
	};
}

/**
 * Runs the steps of a creation in order: create the project, make its autonomy the chosen level, then send
 * the first message. The autonomy needs neither a repository nor a started coordinator, so it comes before
 * the message, which may have to wait. Progress is saved after each step; a finished creation clears the saved plan.
 */
export async function runCloudProjectCreate(plan: ICloudProjectCreatePlan, steps: ICloudProjectCreateSteps, storage: ICloudProjectCreateStorage): Promise<CloudProjectCreateOutcome> {
	let current = plan;
	const advance = (change: Partial<ICloudProjectCreatePlan>) => {
		current = { ...current, ...change };
		storage.save(current);
	};
	storage.save(current);

	if (!current.projectId) {
		try {
			const created = await steps.create(current.createRequest);
			advance({ projectId: created.projectId, coordinatorSessionId: created.coordinatorSessionId });
		} catch (error) {
			return { kind: 'failed', step: 'create', error, projectId: undefined };
		}
	}
	const projectId = current.projectId!;

	if (current.autonomy && !current.autonomySet) {
		try {
			await steps.ensureAutonomy(projectId, current.autonomy, current.autonomyCommandId);
			advance({ autonomySet: true });
		} catch (error) {
			return { kind: 'failed', step: 'autonomy', error, projectId };
		}
	}

	if (current.firstMessage && !current.messageSent) {
		try {
			const sessionId = current.coordinatorSessionId ?? await steps.getCoordinatorSessionId(projectId);
			if (!sessionId) {
				return { kind: 'waitingForCoordinator', projectId };
			}
			advance({ coordinatorSessionId: sessionId });
			const stored = current.messageAttempted ? await steps.wasCommandAccepted(current.sendCommandId) : undefined;
			if (stored === true) {
				advance({ messageSent: true });
			} else {
				if (stored === 'rejected') {
					advance({ sendCommandId: createCloudProjectsCommandId(), messageAttempted: false });
				}
				advance({ messageAttempted: true });
				await steps.sendFirstMessage(sessionId, current.sendCommandId, current.firstMessage);
				advance({ messageSent: true });
			}
		} catch (error) {
			// A refusal the service stored (HTTP 200 with status "rejected") is final for this identifier.
			if (error instanceof CloudProjectsApiError && error.status === 200 && !error.outcomeUnknown) {
				advance({ sendCommandId: createCloudProjectsCommandId(), messageAttempted: false });
			}
			return { kind: 'failed', step: 'send', error, projectId };
		}
	}

	storage.save(undefined);
	return { kind: 'done', projectId };
}

/**
 * The name of a new project: the first non-empty line of its first message, shortened to `maxLength` characters,
 * or else "New project" followed by the smallest number that no existing project already uses.
 */
export function getCloudProjectNameFromMessage(message: string, existingNames: readonly string[], maxLength: number): string {
	const firstLine = message.split(/\r\n|\r|\n/).map(line => line.replace(/[\u0000-\u001F\u007F-\u009F]/gu, ' ').trim()).find(line => line.length > 0);
	if (firstLine) {
		return Array.from(firstLine).slice(0, maxLength).join('').trim();
	}
	const taken = new Set(existingNames.map(name => name.trim().toLowerCase()));
	for (let number = 1; ; number++) {
		const name = number === 1 ? localize('cloudProjects.name.default', "New project") : localize('cloudProjects.name.defaultNumbered', "New project {0}", number);
		if (!taken.has(name.toLowerCase())) {
			return name;
		}
	}
}

/** Checks a project name: not empty, at most `maxLength` characters, no control characters and no surrounding spaces. */
export function validateCloudProjectName(name: string, maxLength: number): string | undefined {
	if (!name.trim()) {
		return localize('cloudProjects.name.empty', "Enter a name for the project.");
	}
	if (name !== name.trim()) {
		return localize('cloudProjects.name.surroundingSpaces', "The name can't start or end with a space.");
	}
	if (/[\u0000-\u001F\u007F-\u009F]/u.test(name)) {
		return localize('cloudProjects.name.controlCharacters', "The name can't contain control characters.");
	}
	if (Array.from(name).length > maxLength) {
		return localize('cloudProjects.name.tooLong', "The name can be at most {0} characters long.", maxLength);
	}
	return undefined;
}

/** What a refused creation means in plain words, or `undefined` when the service's own text is the best there is. */
export function describeCloudProjectCreateError(error: unknown): string | undefined {
	if (!(error instanceof CloudProjectsApiError)) {
		return undefined;
	}
	switch (error.code) {
		case 'project_exists':
			return localize('cloudProjects.create.error.exists', "A project with this name already exists. Choose another name.");
		case 'command_conflict':
			return localize('cloudProjects.create.error.commandConflict', "This request conflicts with an earlier one that had different details. Start again.");
		case 'project_deleted':
			return localize('cloudProjects.create.error.deleted', "This project was deleted.");
		case 'kit_already_applied':
			return localize('cloudProjects.create.error.kitApplied', "The starter set was already applied to this project.");
		case 'projects_disabled':
			return localize('cloudProjects.create.error.disabled', "Projects are turned off for your account.");
		case 'project_limit':
			return localize('cloudProjects.create.error.limit', "You have reached the number of projects you can have. Delete one to create another.");
		case 'github_quota_reserved':
			return localize('cloudProjects.create.error.quota', "GitHub's request limit is reserved for work already running. Try again in a few minutes.");
		case 'project_repository_not_connected':
			return error.status === 409
				? localize('cloudProjects.create.error.connectFailed', "Connecting a repository failed. Try again.")
				: localize('cloudProjects.create.error.notReadable', "Your GitHub access can't read one of the repositories, so nothing was created.");
		default:
			return undefined;
	}
}

/** What a refused repository search means in plain words, or `undefined` when the service's own text is the best there is. */
export function describeCloudProjectRepositorySearchError(error: unknown): string | undefined {
	if (!(error instanceof CloudProjectsApiError)) {
		return undefined;
	}
	switch (error.code) {
		case 'invalid_repository_search':
			return localize('cloudProjects.repositories.search.invalid', "That search text can't be used. Change it and try again.");
		case 'github_search_unavailable':
			return localize('cloudProjects.repositories.search.githubUnavailable', "GitHub's search isn't available right now. Try again in a moment.");
		case 'repository_search_unavailable':
			return localize('cloudProjects.repositories.search.unavailable', "Repository search isn't available right now. Try again in a moment.");
		default:
			return undefined;
	}
}
