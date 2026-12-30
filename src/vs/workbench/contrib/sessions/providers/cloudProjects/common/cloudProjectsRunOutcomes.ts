/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';

/** The parts of an automation run that decide whether it failed and what to tell the person. */
export interface ICloudProjectRunOutcomeFields {
	readonly state: string;
	readonly outcome?: string;
	readonly code?: string;
	readonly codeDetail?: string;
	readonly startFailureMessage?: string;
	readonly blockedGuidance?: string;
	/** Set when a later run took over from this one. */
	readonly retriedBy?: string;
}

/** Codes that end a run without it being a failure. */
const nonFailureCodes: ReadonlySet<string> = new Set(['execution_input_coalesced', 'execution_busy_skipped', 'superseded']);

/**
 * Whether a run counts as failed. Only the outcome decides: a blocked state or the presence of blocked details
 * does not. Runs that were combined, skipped as busy, superseded, continued after a definition change or taken over by a later run are not failures.
 */
export function isCloudProjectRunFailure(run: ICloudProjectRunOutcomeFields): boolean {
	if (run.outcome !== 'failed' && run.outcome !== 'cancelled') {
		return false;
	}
	if (run.retriedBy) {
		return false;
	}
	if (run.code && nonFailureCodes.has(run.code)) {
		return false;
	}
	return !(run.code === 'definition_changed' && run.codeDetail === 'continued');
}

function describeCodeDetail(codeDetail: string | undefined): string | undefined {
	switch (codeDetail) {
		case 'owner_stopped':
			return localize('cloudProjects.runOutcome.detail.ownerStopped', "You stopped it.");
		case 'auth_required':
		case 'credential_expired':
			return localize('cloudProjects.runOutcome.detail.signIn', "Sign-in is needed or has expired.");
		case 'sandbox_capacity_exceeded':
		case 'capacity_wait_expired':
			return localize('cloudProjects.runOutcome.detail.capacity', "No sandbox was free in time.");
		case 'sandbox_provisioning_failed':
		case 'startup_stalled':
		case 'startup_recovery_exhausted':
			return localize('cloudProjects.runOutcome.detail.sandbox', "The sandbox didn't start.");
		case 'environment_gone':
			return localize('cloudProjects.runOutcome.detail.environmentGone', "The environment is gone.");
		case 'github_rate_limited':
		case 'github_secondary_rate_limited':
		case 'github_quota_cancelled':
			return localize('cloudProjects.runOutcome.detail.githubLimit', "GitHub's usage limit was reached.");
		case 'daily_budget_exhausted':
			return localize('cloudProjects.runOutcome.detail.budget', "The daily budget was used up.");
		case 'item_closed':
			return localize('cloudProjects.runOutcome.detail.itemClosed', "Its issue or pull request was closed.");
		default:
			return undefined;
	}
}

function describeCode(code: string | undefined): string | undefined {
	switch (code) {
		case 'model_selection_rejected':
			return localize('cloudProjects.runOutcome.code.modelRejected', "The session refused the model this automation asks for.");
		case 'model_selection_failed':
			return localize('cloudProjects.runOutcome.code.modelFailed', "The model couldn't be set.");
		case 'session_terminal':
			return localize('cloudProjects.runOutcome.code.sessionTerminal', "Its session ended before the run could finish.");
		case 'session_deleted':
			return localize('cloudProjects.runOutcome.code.sessionDeleted', "Its session was deleted.");
		case 'prompt_rejected':
			return localize('cloudProjects.runOutcome.code.promptRejected', "The session refused the automation's instructions.");
		case 'prompt_delivery_unknown':
			return localize('cloudProjects.runOutcome.code.promptUnknown', "It isn't known whether the instructions arrived, so the work may have started.");
		case 'command_delivery_failed':
			return localize('cloudProjects.runOutcome.code.commandDelivery', "The request to start the run could not be delivered.");
		case 'turn_failed':
			return localize('cloudProjects.runOutcome.code.turnFailed', "The agent ended with an error or never got going.");
		case 'repository_access_denied':
			return localize('cloudProjects.runOutcome.code.repositoryAccess', "Access to the repository was denied.");
		case 'github_auth_required':
			return localize('cloudProjects.runOutcome.code.githubAuth', "GitHub sign-in is needed.");
		case 'repository_archived':
			return localize('cloudProjects.runOutcome.code.archived', "The repository is archived.");
		case 'repository_empty':
			return localize('cloudProjects.runOutcome.code.empty', "The repository is empty.");
		case 'authority_expired':
			return localize('cloudProjects.runOutcome.code.authorityExpired', "The automation's permission expired. Save the automation again.");
		case 'authority_denied':
			return localize('cloudProjects.runOutcome.code.authorityDenied', "The automation's permission was denied.");
		case 'environment_unavailable':
			return localize('cloudProjects.runOutcome.code.environment', "The environment is not available.");
		case 'automation_tools_unavailable':
			return localize('cloudProjects.runOutcome.code.tools', "A tool the automation uses is not available.");
		case 'admission_limit':
			return localize('cloudProjects.runOutcome.code.admission', "A usage or capacity limit stopped it.");
		case 'definition_changed':
			return localize('cloudProjects.runOutcome.code.definitionChanged', "The automation was edited, disabled or deleted before the run finished starting.");
		case 'automation_disabled':
			return localize('cloudProjects.runOutcome.code.disabled', "The automation is disabled.");
		case 'project_stopped':
			return localize('cloudProjects.runOutcome.code.projectStopped', "The project is stopped.");
		case 'project_deleted':
			return localize('cloudProjects.runOutcome.code.projectDeleted', "The project was deleted.");
		case 'execution_input_coalesced':
			return localize('cloudProjects.runOutcome.code.coalesced', "It was combined with another queued run.");
		case 'execution_busy_skipped':
			return localize('cloudProjects.runOutcome.code.busy', "It was skipped because the automation was already busy.");
		case 'superseded':
			return localize('cloudProjects.runOutcome.code.superseded', "A later run took its place.");
		default:
			return undefined;
	}
}

/**
 * The sentence that explains why a run ended as it did, or `undefined` for a run that completed or is still active.
 * In order: the service's own start failure message, its guidance, a sentence for the detail, one for the code, then a general sentence.
 * Details, causes and codes the client does not know are never shown.
 */
export function describeCloudProjectRunProblem(run: ICloudProjectRunOutcomeFields): string | undefined {
	if (run.outcome !== 'failed' && run.outcome !== 'cancelled' && run.outcome !== 'skipped') {
		return undefined;
	}
	const message = run.startFailureMessage?.trim() || run.blockedGuidance?.trim() || describeCodeDetail(run.codeDetail) || describeCode(run.code);
	if (message) {
		return message;
	}
	if (run.outcome === 'skipped') {
		return localize('cloudProjects.runOutcome.skipped', "The run was skipped.");
	}
	return localize('cloudProjects.runOutcome.general', "The run did not finish. The service gave no further reason.");
}
