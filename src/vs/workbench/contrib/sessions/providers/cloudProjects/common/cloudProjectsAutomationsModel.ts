/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter, Event } from '../../../../../../base/common/event.js';
import { generateUuid } from '../../../../../../base/common/uuid.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../../nls.js';
import { describeAutomationCron, validateAutomationCron } from '../../../../../../platform/agentHost/common/automationCron.js';
import { sanitizeCloudProjectsText } from './cloudProjectsDataModels.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { ICloudProjectAutomationsProvider } from './cloudProjectsAutomationsClient.js';
import {
	CloudProjectAutomationTrigger,
	ICloudProjectAutomation,
	ICloudProjectAutomationDetails,
	ICloudProjectAutomationInput,
	ICloudProjectAutomationOriginal,
	ICloudProjectAutomationSelection,
	ICloudProjectAutomationUsage,
	CloudProjectAutomationCredentialInput,
	ICloudProjectAutomationCredentials,
	ICloudProjectAutomationRevision,
	ICloudProjectAutomationRevisionSummary,
	ICloudProjectAutomationRevisionsPage,
	ICloudProjectAutomationProposal,
	ICloudProjectAutomationProposalDetail,
	ICloudProjectAutomationRun,
	ICloudProjectAutomationRunOutput,
	ICloudProjectAutomationModelOption,
	ICloudProjectTriggerCatalogEntry,
	ICloudProjectTriggerValidation,
} from './cloudProjectsAutomationsTypes.js';
import { createCloudProjectsCommandId } from './cloudProjects.js';
import { classifyCloudProjectsError, CloudProjectErrorKind } from './cloudProjectsManagement.js';
import { CloudProjectsWriteResult, CloudProjectsWriteStatus, ICloudProjectsWriteUi, runCloudProjectsWrite } from './cloudProjectsWriteRunner.js';

/** The service counts the size of text in UTF-8 bytes. */
export const MAX_AUTOMATION_NAME_BYTES = 256;
export const MAX_AUTOMATION_PROMPT_BYTES = 24_000;
export const MAX_AUTOMATION_TRIGGERS = 100;
export const MAX_AUTOMATION_RECORD_BYTES = 30_000;

const textEncoder = new TextEncoder();

/** The number of bytes of `value` in UTF-8. */
export function getUtf8ByteLength(value: string): number {
	return textEncoder.encode(value).length;
}
/** The service allows this many credentials on one automation. */
export const MAX_AUTOMATION_CREDENTIALS = 8;
/** The largest secret value, in UTF-8 bytes. */
export const MAX_AUTOMATION_SECRET_BYTES = 16 * 1024;
const credentialNamePattern = /^[a-z][a-z0-9_-]{0,63}$/;
const credentialAudiencePattern = /^[\x21-\x7e]{1,256}$/;

/** Returns why a credential cannot be written, or `undefined`. The text of a secret is never part of the message. */
export function validateCloudProjectCredential(name: string, input: CloudProjectAutomationCredentialInput | undefined, existing: readonly string[]): string | undefined {
	if (!credentialNamePattern.test(name)) {
		return localize('cloudProjects.automations.credentials.name.invalid', "The name must start with a lowercase letter and can then use lowercase letters, digits, hyphens and underscores, up to 64 characters.");
	}
	if (!existing.includes(name) && existing.length >= MAX_AUTOMATION_CREDENTIALS) {
		return localize('cloudProjects.automations.credentials.tooMany', "An automation can have at most {0} credentials. Remove one first.", MAX_AUTOMATION_CREDENTIALS);
	}
	if (input?.kind === 'oidc' && !credentialAudiencePattern.test(input.audience)) {
		return localize('cloudProjects.automations.credentials.audience.invalid', "The audience must be 1 to 256 visible ASCII characters, without spaces.");
	}
	if (input?.kind === 'secret') {
		if (!input.value) {
			return localize('cloudProjects.automations.credentials.secret.empty', "Enter the secret value.");
		}
		if (getUtf8ByteLength(input.value) > MAX_AUTOMATION_SECRET_BYTES) {
			return localize('cloudProjects.automations.credentials.secret.tooLong', "The secret can be at most {0} KiB.", MAX_AUTOMATION_SECRET_BYTES / 1024);
		}
	}
	return undefined;
}

/**
 * The conclusions filter of a completed-check trigger. Only a completed workflow run requires one; for other events a
 * choice is optional and, when empty, the filter is left out. Returns `undefined` when a required one is missing.
 */
export function buildCloudProjectConclusionsFilter(event: string, values: readonly string[]): { readonly conclusions?: readonly string[] } | undefined {
	if (values.length) {
		return { conclusions: values };
	}
	return event === 'workflow_run.completed' ? undefined : {};
}

/** What went wrong with a credential write, in words that never repeat what the service sent, which could echo a value. */
function describeCredentialFailure(error: unknown): string {
	switch (classifyCloudProjectsError(error)) {
		case CloudProjectErrorKind.NotAuthorized:
			return localize('cloudProjects.automations.credentials.notAuthorized', "Only the owner of the automation can change its credentials.");
		case CloudProjectErrorKind.NotFound:
			return localize('cloudProjects.automations.credentials.gone', "The automation or the credential no longer exists.");
		default:
			return localize('cloudProjects.automations.credentials.failed', "The service did not accept the credential. Check the name, audience and value, and that the automation has fewer than {0} credentials.", MAX_AUTOMATION_CREDENTIALS);
	}
}

/** The key under which creating an automation is tracked as in flight. */
export const CREATE_AUTOMATION_KEY = 'create';

//#region Validation and presentation helpers

/** Returns why a cron expression is not usable, or `undefined` when it is. */
export function validateCloudProjectCron(expression: string): string | undefined {
	if (!expression.trim()) {
		return localize('cloudProjects.automations.cron.empty', "Enter a cron expression, for example 0 9 * * 1.");
	}
	try {
		validateAutomationCron(expression, 'UTC');
		return undefined;
	} catch (error) {
		return error instanceof Error ? error.message : String(error);
	}
}

/** Describes a cron expression in words, in UTC as the service runs schedules, or returns it unchanged when it cannot be described. */
export function describeCloudProjectCron(expression: string): string {
	try {
		return localize('cloudProjects.automations.cron.utc', "{0} (UTC)", describeAutomationCron(expression).replace(/\.$/, ''));
	} catch {
		return expression;
	}
}

export interface ICloudProjectAutomationInputErrors {
	readonly name?: string;
	readonly prompt?: string;
	readonly triggers?: string;
	/** Set when the whole record is too large, although each part may be within its limit. */
	readonly record?: string;
	/** One entry per schedule trigger, in order; `undefined` for a valid expression. Empty when the service checks the expressions. */
	readonly cron: readonly (string | undefined)[];
	readonly hasErrors: boolean;
}

/** Checks the input. The expressions are checked here only when `checkCron` is set; otherwise the service does that. */
export function validateCloudProjectAutomationInput(input: ICloudProjectAutomationInput, checkCron = true): ICloudProjectAutomationInputErrors {
	const name = input.name.trim();
	const nameError = !name
		? localize('cloudProjects.automations.name.empty', "Enter a name for the automation.")
		: getUtf8ByteLength(name) > MAX_AUTOMATION_NAME_BYTES
			? localize('cloudProjects.automations.name.tooLong', "The name can be at most {0} bytes long.", MAX_AUTOMATION_NAME_BYTES)
			: undefined;
	const prompt = input.prompt.trim();
	const promptError = !prompt
		? localize('cloudProjects.automations.prompt.empty', "Enter the instructions the automation runs with.")
		: getUtf8ByteLength(prompt) > MAX_AUTOMATION_PROMPT_BYTES
			? localize('cloudProjects.automations.prompt.tooLong', "The instructions can be at most {0} bytes long.", MAX_AUTOMATION_PROMPT_BYTES)
			: undefined;
	const triggersError = input.triggers.length === 0
		? localize('cloudProjects.automations.triggers.empty', "Add at least one trigger.")
		: input.triggers.length > MAX_AUTOMATION_TRIGGERS
			? localize('cloudProjects.automations.triggers.tooMany', "An automation can have at most {0} triggers.", MAX_AUTOMATION_TRIGGERS)
			: undefined;
	const cron = checkCron ? input.triggers.flatMap(trigger => trigger.kind === 'schedule' ? [validateCloudProjectCron(trigger.cron)] : []) : [];
	const recordError = !nameError && !promptError && !triggersError && getUtf8ByteLength(name) + getUtf8ByteLength(prompt) + getUtf8ByteLength(JSON.stringify(input.triggers.map(trigger => trigger.kind === 'other' ? trigger.raw : trigger))) > MAX_AUTOMATION_RECORD_BYTES
		? localize('cloudProjects.automations.record.tooLong', "The automation is too large. Shorten the instructions or remove triggers so it is at most {0} bytes.", MAX_AUTOMATION_RECORD_BYTES)
		: undefined;
	return { name: nameError, prompt: promptError, triggers: triggersError, record: recordError, cron, hasErrors: !!nameError || !!promptError || !!triggersError || !!recordError || cron.some(error => error !== undefined) };
}

export const MAX_ITEM_LABEL_GROUPS = 16;
export const MAX_ITEM_LABELS_PER_GROUP = 16;

const itemLabelEvents = new Set(['issues', 'pull_request', 'issue_comment', 'pull_request_review', 'pull_request_review_comment']);
const itemLabelCompletedOnlyEvents = new Set(['check_run', 'check_suite', 'workflow_run', 'workflow_job']);

/**
 * Whether an event can be limited to items with certain labels: every action of issue, pull request, comment and review
 * events (labeling included, next to `labels`), and only the completed action of check and workflow events.
 */
export function supportsCloudProjectItemLabels(event: string): boolean {
	const [name, action] = event.split('.');
	return itemLabelEvents.has(name) || (itemLabelCompletedOnlyEvents.has(name) && action === 'completed');
}

/**
 * Reads `itemLabels`: a list of groups, where an item matches when all labels of at least one group apply, and a label
 * starting with `!` must be absent. Returns `undefined` for anything else, including labels the text form cannot hold,
 * so that such a value is shown but kept exactly as stored.
 */
export function readCloudProjectItemLabelGroups(value: unknown): string[][] | undefined {
	if (!Array.isArray(value) || value.length > MAX_ITEM_LABEL_GROUPS) {
		return undefined;
	}
	const groups: string[][] = [];
	for (const group of value) {
		if (!Array.isArray(group) || !group.length || group.length > MAX_ITEM_LABELS_PER_GROUP) {
			return undefined;
		}
		const labels: string[] = [];
		for (const label of group) {
			if (typeof label !== 'string' || !label.trim() || label !== label.trim() || /[,;]/.test(label)) {
				return undefined;
			}
			labels.push(label);
		}
		groups.push(labels);
	}
	return groups;
}

/** Groups are separated by semicolons and labels by commas, for example `bug, !wontfix; docs`. */
export function formatCloudProjectItemLabelGroups(groups: readonly (readonly string[])[]): string {
	return groups.map(group => group.join(', ')).join('; ');
}

/** Reads what a person typed. Only blank text means no restriction; separators without labels are an error. Reports the first problem as text. */
export function parseCloudProjectItemLabelsText(text: string): { readonly groups: string[][]; readonly error?: undefined } | { readonly error: string; readonly groups?: undefined } {
	if (!text.trim()) {
		return { groups: [] };
	}
	const groups: string[][] = [];
	for (const part of text.split(';')) {
		const labels = part.split(',').map(label => label.trim()).filter(label => label);
		if (labels.length) {
			groups.push(labels);
		}
	}
	if (!groups.length) {
		return { error: localize('cloudProjects.automations.itemLabels.noLabels', "Write at least one label, or leave this empty for no restriction.") };
	}
	if (groups.length > MAX_ITEM_LABEL_GROUPS) {
		return { error: localize('cloudProjects.automations.itemLabels.tooManyGroups', "Use at most {0} groups.", MAX_ITEM_LABEL_GROUPS) };
	}
	if (groups.some(group => group.length > MAX_ITEM_LABELS_PER_GROUP)) {
		return { error: localize('cloudProjects.automations.itemLabels.tooManyLabels', "Use at most {0} labels in a group.", MAX_ITEM_LABELS_PER_GROUP) };
	}
	if (groups.some(group => group.some(label => label === '!'))) {
		return { error: localize('cloudProjects.automations.itemLabels.emptyNegation', "Write a label after the !.") };
	}
	return { groups };
}

/** Sets or clears `itemLabels` and leaves every other filter, and any value it cannot represent, untouched. */
export function withCloudProjectItemLabels(filters: Readonly<Record<string, unknown>> | undefined, groups: readonly (readonly string[])[]): Record<string, unknown> {
	const { itemLabels: _previous, ...rest } = filters ?? {};
	return groups.length ? { ...rest, itemLabels: groups.map(group => [...group]) } : rest;
}

/** A short, plain description of when an automation starts. */
export function describeCloudProjectTrigger(trigger: CloudProjectAutomationTrigger): string {
	if (trigger.kind === 'schedule') {
		return describeCloudProjectCron(trigger.cron);
	}
	if (trigger.kind !== 'event') {
		return localize('cloudProjects.automations.trigger.other', "Other trigger");
	}
	const filters = trigger.filters ?? {};
	const list = (value: unknown) => Array.isArray(value) ? value.filter((item): item is string => typeof item === 'string').map(item => sanitizeCloudProjectsText(item, 100)).join(', ') : '';
	const parts: string[] = [];
	const labels = list(filters.labels);
	if (labels) {
		parts.push(localize('cloudProjects.automations.trigger.labels', "labels: {0}", labels));
	}
	const itemLabels = readCloudProjectItemLabelGroups(filters.itemLabels);
	if (itemLabels?.length) {
		parts.push(localize('cloudProjects.automations.trigger.itemLabels', "item labels: {0}", formatCloudProjectItemLabelGroups(itemLabels.map(group => group.map(label => sanitizeCloudProjectsText(label, 100))))));
	} else if (filters.itemLabels !== undefined && !itemLabels) {
		parts.push(localize('cloudProjects.automations.trigger.itemLabelsOther', "other item label rules"));
	}
	const conclusions = list(filters.conclusions);
	if (conclusions) {
		parts.push(localize('cloudProjects.automations.trigger.conclusions', "conclusions: {0}", conclusions));
	}
	if (typeof filters.merged === 'boolean') {
		parts.push(filters.merged ? localize('cloudProjects.automations.trigger.merged', "merged") : localize('cloudProjects.automations.trigger.notMerged', "not merged"));
	}
	if (typeof filters.draft === 'boolean') {
		parts.push(filters.draft ? localize('cloudProjects.automations.trigger.draft', "drafts only") : localize('cloudProjects.automations.trigger.ready', "ready for review only"));
	}
	const event = sanitizeCloudProjectsText(trigger.event, 100);
	return parts.length ? `${event} (${parts.join('; ')})` : event;
}

/**
 * Whether an automation belongs to the project. The automation's own project wins over the selector preview;
 * one without a project is a member only when the preview lists it.
 */
export function isCloudProjectAutomationMember(automation: ICloudProjectAutomation, projectId: string, previewMembers: ReadonlySet<string> | undefined): boolean {
	if (automation.projectId !== undefined) {
		return automation.projectId === projectId;
	}
	return !previewMembers || previewMembers.has(getAutomationKey(automation));
}

/** Whether the signed-in user created the automation. The creator is a numeric GitHub user id; anyone else is not named. */
export function isCloudProjectAutomationCreatedBy(automation: { readonly creatorId?: string }, currentUserId: string | undefined): boolean {
	return !!currentUserId && !!automation.creatorId && automation.creatorId === currentUserId;
}

/** Whether a run is still going and so can be stopped. Run states are an open set, so only the known active one counts. */
export function canStopCloudProjectAutomationRun(run: ICloudProjectAutomationRun): boolean {
	return run.outcome === undefined && (run.state === 'running' || run.state === 'started');
}

export function getAutomationKey(automation: { readonly repositoryId: string; readonly automationId: string }): string {
	return `${automation.repositoryId}/${automation.automationId}`;
}

const conflictCodes = new Set(['automation_generation_conflict', 'proposal_changed', 'proposal_not_pending', 'operation_conflict', 'automation_revision_conflict']);

/** Reports a change the service refused because the data moved on as a precondition failure, so it is re-read rather than sent again. */
async function guardConflict<T>(perform: () => Promise<T>): Promise<T> {
	try {
		return await perform();
	} catch (error) {
		if (error instanceof CloudProjectsApiError && conflictCodes.has(error.code)) {
			throw new CloudProjectsApiError(error.message, 'precondition_failed', 409, false);
		}
		throw error;
	}
}

/** Words the refusals of a save clearly. Other codes keep the message of the service. */
async function guardSave<T>(perform: () => Promise<T>): Promise<T> {
	try {
		return await guardConflict(perform);
	} catch (error) {
		if (error instanceof CloudProjectsApiError) {
			const message = error.code === 'automation_name_conflict' ? localize('cloudProjects.automations.save.nameConflict', "Another automation in this repository already has this name. Choose a different name.")
				: error.code === 'automation_project_required' ? localize('cloudProjects.automations.save.projectRequired', "The automation has to belong to a project.")
					: error.code === 'automation_deleted' ? localize('cloudProjects.automations.save.deleted', "The automation was deleted, so the changes were not saved.")
						: error.code === 'automation_tools_unavailable' ? localize('cloudProjects.automations.save.toolsUnavailable', "A tool this automation uses is not available, so it was not saved.")
							: error.code === 'write_access_required' ? localize('cloudProjects.automations.save.writeAccess', "You need write access to this repository to save automations.")
								: error.code === 'automation_environment_unavailable' ? localize('cloudProjects.automations.save.environment', "The environment this automation runs in is not available, so it was not saved.")
									: undefined;
			if (message) {
				throw new CloudProjectsApiError(message, error.code, 409, false);
			}
		}
		throw error;
	}
}

//#endregion

export type CloudProjectAutomationsState =
	| { readonly kind: 'loading' }
	| { readonly kind: 'notAuthorized' }
	| { readonly kind: 'error'; readonly message: string }
	| {
		readonly kind: 'ready';
		readonly automations: readonly ICloudProjectAutomation[];
		/** Whether some repositories could not be read. */
		readonly partial: boolean;
		/** `false` when the service is not running automations at all. */
		readonly executionEnabled: boolean;
		readonly proposals: readonly ICloudProjectAutomationProposal[];
		/** Whether the proposals could not be read, which leaves the automations usable. */
		readonly proposalsUnavailable: boolean;
		readonly proposalsPartial: boolean;
	};

export type CloudProjectAutomationHistoryState =
	| { readonly kind: 'loading' }
	| { readonly kind: 'error'; readonly message: string }
	| { readonly kind: 'ready'; readonly runs: readonly ICloudProjectAutomationRun[]; readonly exhausted: boolean; readonly details: ICloudProjectAutomationDetails | undefined };

/** After a menu closes, the focus goes back to its button unless an action ran and the focus is somewhere it moved to. */
export function shouldRestoreFocusAfterMenu(actionRan: boolean, focusIsLost: boolean): boolean {
	return !actionRan || focusIsLost;
}

/** The label of an output: its title, else its kind in plain words, else a generic word. Never blank. */
export function getCloudProjectRunOutputLabel(output: ICloudProjectAutomationRunOutput): string {
	const title = output.title.trim();
	if (title) {
		return title;
	}
	switch (output.kind) {
		case 'pull_request': return localize('cloudProjects.automations.outputs.kind.pullRequest', "Pull Request");
		case 'issue': return localize('cloudProjects.automations.outputs.kind.issue', "Issue");
		case 'comment': return localize('cloudProjects.automations.outputs.kind.comment', "Comment");
		case 'commit': return localize('cloudProjects.automations.outputs.kind.commit', "Commit");
		case 'branch': return localize('cloudProjects.automations.outputs.kind.branch', "Branch");
		default: return localize('cloudProjects.automations.outputs.kind.output', "Output");
	}
}

export type CloudProjectAutomationRunOutputsState =
	| { readonly kind: 'loading' }
	| { readonly kind: 'error'; readonly message: string }
	| { readonly kind: 'ready'; readonly outputs: readonly ICloudProjectAutomationRunOutput[]; readonly truncated: boolean };

export type CloudProjectAutomationInsightsState =
	| { readonly kind: 'loading' }
	| { readonly kind: 'error'; readonly message: string }
	| { readonly kind: 'ready'; readonly usage: ICloudProjectAutomationUsage };

export type CloudProjectAutomationCredentialsState =
	| { readonly kind: 'loading' }
	| { readonly kind: 'error'; readonly message: string }
	/** The credentials cannot be read: for the owner only, or not offered for this automation. */
	| { readonly kind: 'unavailable'; readonly message: string }
	| { readonly kind: 'ready'; readonly credentials: ICloudProjectAutomationCredentials };

export const enum CloudProjectCredentialWriteStatus {
	Saved = 'saved',
	/** The service refused it, or it was not valid. */
	Failed = 'failed',
	/** The answer was lost. Nothing was sent again; the list is read again and the person decides. */
	Unconfirmed = 'unconfirmed',
}

export type CloudProjectAutomationRevisionsState =
	| { readonly kind: 'loading' }
	| { readonly kind: 'error'; readonly message: string }
	| { readonly kind: 'ready'; readonly revisions: readonly ICloudProjectAutomationRevisionSummary[]; readonly nextCursor: string | undefined; readonly partial: boolean; readonly loadingMore: boolean; readonly details: ReadonlyMap<string, ICloudProjectAutomationRevision | 'loading' | 'error'> };

/** The number of days the insights of an automation cover. */
export const AUTOMATION_INSIGHTS_DAYS = 14;

/** The longest the extra instructions of one run may be, in bytes. */
export const MAX_RUN_PROMPT_BYTES = MAX_AUTOMATION_PROMPT_BYTES;

export type CloudProjectAutomationProposalDetailState =
	| { readonly kind: 'loading' }
	| { readonly kind: 'error'; readonly message: string }
	| { readonly kind: 'ready'; readonly detail: ICloudProjectAutomationProposalDetail };

function errorMessage(error: unknown): string {
	return error instanceof Error ? error.message : String(error);
}

/**
 * Holds the automations of one project and performs the commands on them. Reading only lists data. Every write keeps
 * one identifier across retries after an unknown outcome, and a write is never sent again after a known failure.
 */
export class CloudProjectAutomationsModel extends Disposable {

	private readonly _onDidChange = this._register(new Emitter<void>());
	readonly onDidChange: Event<void> = this._onDidChange.event;

	private _state: CloudProjectAutomationsState = { kind: 'loading' };
	private _generation = 0;
	private readonly _history = new Map<string, CloudProjectAutomationHistoryState>();
	private readonly _runOutputs = new Map<string, CloudProjectAutomationRunOutputsState>();
	private readonly _runOutputsGeneration = new Map<string, number>();
	private readonly _insights = new Map<string, CloudProjectAutomationInsightsState>();
	private readonly _credentials = new Map<string, CloudProjectAutomationCredentialsState>();
	private readonly _revisions = new Map<string, CloudProjectAutomationRevisionsState>();
	private readonly _historyGeneration = new Map<string, number>();
	private readonly _proposalDetails = new Map<string, CloudProjectAutomationProposalDetailState>();
	private readonly _busy = new Set<string>();
	/** What the last read of the selectors said, when it could be read. */
	private _selection: ICloudProjectAutomationSelection | undefined;
	/** The command of the last save of each automation, kept so that the same values are sent as the same command. */
	private readonly _commands = new Map<string, { readonly signature: string; readonly commandId: string; readonly definitionId: string }>();

	constructor(
		readonly projectId: string,
		private readonly _getRepositoryIds: () => readonly string[],
		private readonly _provider: ICloudProjectAutomationsProvider,
		private readonly _ui: ICloudProjectsWriteUi,
	) {
		super();
	}

	get state(): CloudProjectAutomationsState {
		return this._state;
	}

	/** Whether the service can check triggers and preview their next run. */
	get canValidateTriggers(): boolean {
		return !!this._provider.authoring?.validateTriggers;
	}

	validateTriggers(repositoryId: string, triggers: readonly CloudProjectAutomationTrigger[], automationId?: string): Promise<ICloudProjectTriggerValidation> {
		return this._provider.authoring!.validateTriggers!(repositoryId, triggers, automationId);
	}

	/** The models to choose from, or an empty list when they cannot be read, which leaves the model as it is. */
	async listModels(): Promise<readonly ICloudProjectAutomationModelOption[]> {
		try {
			return await this._provider.authoring?.listModels?.() ?? [];
		} catch {
			return [];
		}
	}

	/** The events that can start an automation, or an empty list when they cannot be read. */
	async getTriggerCatalog(): Promise<readonly ICloudProjectTriggerCatalogEntry[]> {
		try {
			return await this._provider.authoring?.getTriggerCatalog?.() ?? [];
		} catch {
			return [];
		}
	}

	/** Whether automations can be created, edited and deleted.  */
	get canAuthor(): boolean {
		return !!this._provider.authoring;
	}

	getHistory(automation: ICloudProjectAutomation): CloudProjectAutomationHistoryState | undefined {
		return this._history.get(getAutomationKey(automation));
	}

	getRunOutputs(run: ICloudProjectAutomationRun): CloudProjectAutomationRunOutputsState | undefined {
		return this._runOutputs.get(run.runId);
	}

	/** Whether the runs of this service have outputs that can be read. */
	get canReadRunOutputs(): boolean {
		return !!this._provider.getRunOutputs;
	}

	/** Reads the outputs of one run. Called when the run is expanded, never for the whole history. */
	async loadRunOutputs(automation: ICloudProjectAutomation, run: ICloudProjectAutomationRun): Promise<void> {
		if (!this._provider.getRunOutputs) {
			return;
		}
		const generation = (this._runOutputsGeneration.get(run.runId) ?? 0) + 1;
		this._runOutputsGeneration.set(run.runId, generation);
		this._runOutputs.set(run.runId, { kind: 'loading' });
		this._onDidChange.fire();
		let next: CloudProjectAutomationRunOutputsState;
		try {
			next = { kind: 'ready', ...await this._provider.getRunOutputs(automation, run) };
		} catch (error) {
			next = { kind: 'error', message: errorMessage(error) };
		}
		// Only the latest load of a run may answer.
		if (!this._store.isDisposed && this._runOutputsGeneration.get(run.runId) === generation) {
			this._runOutputs.set(run.runId, next);
			this._onDidChange.fire();
		}
	}

	getProposalDetail(proposal: ICloudProjectAutomationProposal): CloudProjectAutomationProposalDetailState | undefined {
		return this._proposalDetails.get(proposal.proposalId);
	}

	/** Whether a command on the automation or proposal with that key, or on creating one, is in flight. */
	isBusy(key: string): boolean {
		return this._busy.has(key);
	}

	/** Reloads the automations and proposals. A slower earlier refresh never replaces the result of a later one. */
	async refresh(options: { readonly showLoading?: boolean } = {}): Promise<void> {
		const generation = ++this._generation;
		if (options.showLoading) {
			this._setState({ kind: 'loading' });
		}
		const [automations, proposals, selection] = await Promise.allSettled([
			this._provider.listAutomations(this._getRepositoryIds()),
			this._provider.listProposals(this.projectId),
			this._provider.getProjectSelection?.(this.projectId) ?? Promise.resolve(undefined),
		]);
		if (generation !== this._generation || this._store.isDisposed) {
			return;
		}
		this._selection = selection.status === 'fulfilled' ? selection.value : undefined;
		const members = selection.status === 'fulfilled' && selection.value ? selection.value.members : undefined;
		if (automations.status === 'rejected') {
			this._setState(classifyCloudProjectsError(automations.reason) === CloudProjectErrorKind.NotAuthorized
				? { kind: 'notAuthorized' }
				: { kind: 'error', message: errorMessage(automations.reason) });
			return;
		}
		this._setState({
			kind: 'ready',
			automations: automations.value.automations.filter(automation => isCloudProjectAutomationMember(automation, this.projectId, members)),
			// Without the project's own list, the list cannot be told apart from other automations.
			partial: automations.value.partial || !members || (selection.status === 'fulfilled' && !!selection.value?.partial),
			executionEnabled: automations.value.executionEnabled,
			proposals: proposals.status === 'fulfilled' ? proposals.value.proposals : [],
			proposalsUnavailable: proposals.status === 'rejected',
			proposalsPartial: proposals.status === 'fulfilled' && proposals.value.partial,
		});
	}

	/** Loads the run history and, as far as it can be read, the details such as the next run. */
	async loadHistory(automation: ICloudProjectAutomation): Promise<void> {
		const key = getAutomationKey(automation);
		const generation = (this._historyGeneration.get(key) ?? 0) + 1;
		this._historyGeneration.set(key, generation);
		this._history.set(key, { kind: 'loading' });
		this._onDidChange.fire();
		let next: CloudProjectAutomationHistoryState;
		try {
			const [runs, details] = await Promise.allSettled([
				this._provider.listRuns(automation.repositoryId, automation.automationId),
				this._provider.getAutomation(automation.repositoryId, automation.automationId),
			]);
			if (runs.status === 'rejected') {
				throw runs.reason;
			}
			next = { kind: 'ready', runs: runs.value.runs, exhausted: runs.value.exhausted, details: details.status === 'fulfilled' ? details.value : undefined };
		} catch (error) {
			next = { kind: 'error', message: errorMessage(error) };
		}
		if (this._historyGeneration.get(key) === generation && !this._store.isDisposed) {
			this._history.set(key, next);
			this._onDidChange.fire();
		}
	}

	async loadProposalDetail(proposal: ICloudProjectAutomationProposal): Promise<void> {
		this._proposalDetails.set(proposal.proposalId, { kind: 'loading' });
		this._onDidChange.fire();
		let next: CloudProjectAutomationProposalDetailState;
		try {
			next = { kind: 'ready', detail: await this._provider.getProposal(proposal) };
		} catch (error) {
			next = { kind: 'error', message: errorMessage(error) };
		}
		if (!this._store.isDisposed) {
			this._proposalDetails.set(proposal.proposalId, next);
			this._onDidChange.fire();
		}
	}

	setEnabled(automation: ICloudProjectAutomation, enabled: boolean): Promise<CloudProjectsWriteResult<void>> {
		const label = enabled ? localize('cloudProjects.automations.action.enable', "Enabling the automation") : localize('cloudProjects.automations.action.disable', "Disabling the automation");
		return this._write(getAutomationKey(automation), label, commandId => guardConflict(() => this._provider.setEnabled(automation, enabled, commandId)));
	}

	/** Whether the credentials of an automation can be managed at all. */
	get canManageCredentials(): boolean {
		return !!this._provider.credentials;
	}

	getCredentials(automation: ICloudProjectAutomation): CloudProjectAutomationCredentialsState | undefined {
		return this._credentials.get(getAutomationKey(automation));
	}

	async loadCredentials(automation: ICloudProjectAutomation): Promise<void> {
		const credentials = this._provider.credentials;
		if (!credentials) {
			return;
		}
		const key = getAutomationKey(automation);
		if (this._credentials.get(key)?.kind !== 'ready') {
			this._credentials.set(key, { kind: 'loading' });
			this._onDidChange.fire();
		}
		let next: CloudProjectAutomationCredentialsState;
		try {
			next = { kind: 'ready', credentials: await credentials.list(automation) };
		} catch (error) {
			const kind = classifyCloudProjectsError(error);
			next = kind === CloudProjectErrorKind.NotAuthorized
				? { kind: 'unavailable', message: localize('cloudProjects.automations.credentials.ownerOnly', "Only the owner of the automation can see its credentials.") }
				: kind === CloudProjectErrorKind.NotFound
					? { kind: 'unavailable', message: localize('cloudProjects.automations.credentials.notOffered', "Credentials are not available for this automation.") }
					: { kind: 'error', message: errorMessage(error) };
		}
		if (!this._store.isDisposed) {
			this._credentials.set(key, next);
			this._onDidChange.fire();
		}
	}

	/**
	 * Writes one credential once. After an unknown outcome nothing is sent again, because a secret must not be resent on its
	 * own: the list is read again and the person enters it again if it is not there. Failures never repeat the service's text.
	 */
	async saveCredential(automation: ICloudProjectAutomation, name: string, input: CloudProjectAutomationCredentialInput): Promise<CloudProjectCredentialWriteStatus> {
		const credentials = this._provider.credentials;
		const current = this._credentials.get(getAutomationKey(automation));
		const existing = current?.kind === 'ready' ? current.credentials.items.map(item => item.name) : [];
		const invalid = validateCloudProjectCredential(name, input, existing);
		if (!credentials || invalid) {
			if (invalid) {
				this._ui.showError(invalid);
			}
			return CloudProjectCredentialWriteStatus.Failed;
		}
		const busyKey = `credentials:${getAutomationKey(automation)}`;
		if (this._busy.has(busyKey)) {
			return CloudProjectCredentialWriteStatus.Failed;
		}
		this._busy.add(busyKey);
		this._onDidChange.fire();
		try {
			await credentials.save(automation, name, input, createCloudProjectsCommandId());
			await this.loadCredentials(automation);
			return CloudProjectCredentialWriteStatus.Saved;
		} catch (error) {
			if (classifyCloudProjectsError(error) === CloudProjectErrorKind.OutcomeUnknown) {
				this._ui.showError(localize('cloudProjects.automations.credentials.unconfirmed', "The service did not confirm that the credential was saved, and it was not sent again. Check the list and enter it again if it is not there."));
				await this.loadCredentials(automation);
				return CloudProjectCredentialWriteStatus.Unconfirmed;
			}
			this._ui.showError(describeCredentialFailure(error));
			return CloudProjectCredentialWriteStatus.Failed;
		} finally {
			this._busy.delete(busyKey);
			if (!this._store.isDisposed) {
				this._onDidChange.fire();
			}
		}
	}

	async removeCredential(automation: ICloudProjectAutomation, name: string): Promise<CloudProjectsWriteResult<void>> {
		const credentials = this._provider.credentials;
		if (!credentials) {
			return { status: CloudProjectsWriteStatus.Failed };
		}
		const busyKey = `credentials:${getAutomationKey(automation)}`;
		if (this._busy.has(busyKey)) {
			return { status: CloudProjectsWriteStatus.Failed };
		}
		this._busy.add(busyKey);
		this._onDidChange.fire();
		try {
			const result = await runCloudProjectsWrite(this._ui, localize('cloudProjects.automations.credentials.action.remove', "Removing the credential"), commandId => credentials.remove(automation, name, commandId));
			if (result.status !== CloudProjectsWriteStatus.Failed) {
				await this.loadCredentials(automation);
			}
			return result;
		} finally {
			this._busy.delete(busyKey);
			if (!this._store.isDisposed) {
				this._onDidChange.fire();
			}
		}
	}

	getInsights(automation: ICloudProjectAutomation): CloudProjectAutomationInsightsState | undefined {
		return this._insights.get(getAutomationKey(automation));
	}

	getRevisions(automation: ICloudProjectAutomation): CloudProjectAutomationRevisionsState | undefined {
		return this._revisions.get(getAutomationKey(automation));
	}

	async loadInsights(automation: ICloudProjectAutomation): Promise<void> {
		const key = getAutomationKey(automation);
		this._insights.set(key, { kind: 'loading' });
		this._onDidChange.fire();
		let next: CloudProjectAutomationInsightsState;
		try {
			next = { kind: 'ready', usage: await this._provider.getUsage(automation, AUTOMATION_INSIGHTS_DAYS) };
		} catch (error) {
			next = { kind: 'error', message: errorMessage(error) };
		}
		if (!this._store.isDisposed) {
			this._insights.set(key, next);
			this._onDidChange.fire();
		}
	}

	/** Loads the newest changes, or with `more` the next older page. */
	async loadRevisions(automation: ICloudProjectAutomation, more = false): Promise<void> {
		const key = getAutomationKey(automation);
		const previous = this._revisions.get(key);
		const base = more && previous?.kind === 'ready' ? previous : undefined;
		this._revisions.set(key, base ? { ...base, loadingMore: true } : { kind: 'loading' });
		this._onDidChange.fire();
		let next: CloudProjectAutomationRevisionsState;
		try {
			let page: ICloudProjectAutomationRevisionsPage;
			let from = base;
			try {
				page = await this._provider.listRevisions(automation, base?.nextCursor);
			} catch (error) {
				// A cursor the service no longer accepts is started over from the first page.
				if (!base || !(error instanceof CloudProjectsApiError) || error.code !== 'invalid_request') {
					throw error;
				}
				from = undefined;
				page = await this._provider.listRevisions(automation);
			}
			const known = new Set(from?.revisions.map(revision => revision.revisionId));
			next = { kind: 'ready', revisions: [...(from?.revisions ?? []), ...page.revisions.filter(revision => !known.has(revision.revisionId))], nextCursor: page.nextCursor, partial: page.partial || !!from?.partial, loadingMore: false, details: from?.details ?? new Map() };
		} catch (error) {
			next = base ? { ...base, loadingMore: false } : { kind: 'error', message: errorMessage(error) };
			if (base) {
				this._ui.showError(errorMessage(error));
			}
		}
		if (!this._store.isDisposed) {
			this._revisions.set(key, next);
			this._onDidChange.fire();
		}
	}

	/** Loads one past version in full, to show what it said. */
	async loadRevision(automation: ICloudProjectAutomation, revisionId: string): Promise<void> {
		const key = getAutomationKey(automation);
		const state = this._revisions.get(key);
		if (state?.kind !== 'ready') {
			return;
		}
		const set = (value: ICloudProjectAutomationRevision | 'loading' | 'error') => {
			const current = this._revisions.get(key);
			if (current?.kind === 'ready' && !this._store.isDisposed) {
				this._revisions.set(key, { ...current, details: new Map(current.details).set(revisionId, value) });
				this._onDidChange.fire();
			}
		};
		set('loading');
		try {
			set(await this._provider.getRevision(automation, revisionId));
		} catch {
			set('error');
		}
	}

	/**
	 * Starts a run, optionally with extra instructions for this run only. After an unknown outcome the same request
	 * identifier, revision and instructions are sent again, so the run starts at most once.
	 */
	async run(automation: ICloudProjectAutomation, prompt?: string): Promise<CloudProjectsWriteResult<void>> {
		const extra = prompt?.trim() || undefined;
		if (extra && getUtf8ByteLength(extra) > MAX_RUN_PROMPT_BYTES) {
			this._ui.showError(localize('cloudProjects.automations.run.promptTooLong', "The extra instructions can be at most {0} bytes long.", MAX_RUN_PROMPT_BYTES));
			return { status: CloudProjectsWriteStatus.Failed };
		}
		const result = await this._write(getAutomationKey(automation), localize('cloudProjects.automations.action.run', "Running the automation"), requestId => guardConflict(() => this._provider.runNow(automation, requestId, extra)));
		if (result.status === CloudProjectsWriteStatus.Succeeded && this._history.has(getAutomationKey(automation))) {
			await this.loadHistory(automation);
		}
		return result;
	}

	/**
	 * Stops a run. The run is read again first, because it may have finished or moved on. An unconfirmed stop is sent
	 * again identically. A stop the service reports as rejected still means the session is stopped.
	 */
	async stop(automation: ICloudProjectAutomation, run: ICloudProjectAutomationRun): Promise<CloudProjectsWriteResult<void>> {
		const key = getAutomationKey(automation);
		const current = await this._provider.listRuns(automation.repositoryId, automation.automationId).then(page => page.runs.find(candidate => candidate.runId === run.runId), () => run);
		if (!current || !canStopCloudProjectAutomationRun(current)) {
			await this.loadHistory(automation);
			this._ui.showError(localize('cloudProjects.automations.stop.finished', "The run is no longer running."));
			return { status: CloudProjectsWriteStatus.Conflict };
		}
		const result = await this._write(`stop:${run.runId}`, localize('cloudProjects.automations.action.stop', "Stopping the run"), async commandId => {
			const stopped = await this._provider.stopRun(automation, current, commandId);
			if (stopped.status === 'unknown' || stopped.phase === 'uncertain') {
				throw new CloudProjectsApiError(localize('cloudProjects.automations.stop.unconfirmed', "The service did not confirm that the run stopped."), 'unknown_outcome', undefined, true);
			}
		});
		if (this._history.has(key)) {
			await this.loadHistory(automation);
		}
		return result;
	}

	/** Dismisses a proposal. Applying one is decided on GitHub, not here. */
	dismiss(proposal: ICloudProjectAutomationProposal, reason?: string): Promise<CloudProjectsWriteResult<void>> {
		return this._write(proposal.proposalId, localize('cloudProjects.automations.action.dismiss', "Dismissing the proposal"), () => guardConflict(() => this._provider.dismissProposal(proposal, reason)));
	}

	/**
	 * Creates an automation, or changes `automation` when given. Only available when {@link canAuthor}.
	 * Saving the same values again after a failure repeats the same command; changed values are a new command.
	 */
	save(input: ICloudProjectAutomationInput, automation?: ICloudProjectAutomation, original?: ICloudProjectAutomationOriginal): Promise<CloudProjectsWriteResult<void>> {
		const authoring = this._provider.authoring;
		if (!authoring) {
			return Promise.resolve({ status: CloudProjectsWriteStatus.Failed });
		}
		const key = automation ? getAutomationKey(automation) : CREATE_AUTOMATION_KEY;
		const signature = JSON.stringify([input, automation?.generation, original]);
		let command = this._commands.get(key);
		if (command?.signature !== signature) {
			command = { signature, commandId: createCloudProjectsCommandId(), definitionId: automation?.automationId ?? generateUuid() };
			this._commands.set(key, command);
		}
		const { commandId, definitionId } = command;
		const tags = this._selection?.tags.length ? this._selection.tags : undefined;
		const tagsRefused = !automation && !!this._selection?.members && !tags && !this._selection.includesProjectTag;
		const label = automation ? localize('cloudProjects.automations.action.update', "Saving the automation") : localize('cloudProjects.automations.action.create', "Creating the automation");
		return this._write(key, label, id => guardSave(async () => {
			if (tagsRefused) {
				throw new CloudProjectsApiError(localize('cloudProjects.automations.save.noTags', "This project's selectors cannot be turned into tags for a new automation, so it was not created."), 'automation_tags_unavailable', 409, false);
			}
			return authoring.save({ commandId: id, definitionId, projectId: this.projectId, input, automation, original, tags });
		}), commandId).then(result => {
			if (result.status === CloudProjectsWriteStatus.Succeeded) {
				this._commands.delete(key);
			}
			return result;
		});
	}

	delete(automation: ICloudProjectAutomation): Promise<CloudProjectsWriteResult<void>> {
		const authoring = this._provider.authoring;
		if (!authoring) {
			return Promise.resolve({ status: CloudProjectsWriteStatus.Failed });
		}
		return this._write(getAutomationKey(automation), localize('cloudProjects.automations.action.delete', "Deleting the automation"), () => guardConflict(() => authoring.delete(automation)));
	}

	private async _write<T>(key: string, label: string, perform: (id: string) => Promise<T>, commandId?: string): Promise<CloudProjectsWriteResult<T>> {
		if (this._busy.has(key)) {
			return { status: CloudProjectsWriteStatus.Failed };
		}
		this._busy.add(key);
		this._onDidChange.fire();
		try {
			const result = await runCloudProjectsWrite(this._ui, label, perform, commandId);
			if (result.status === CloudProjectsWriteStatus.Succeeded || result.status === CloudProjectsWriteStatus.Conflict || result.status === CloudProjectsWriteStatus.Unknown) {
				await this.refresh();
			}
			return result;
		} finally {
			this._busy.delete(key);
			if (!this._store.isDisposed) {
				this._onDidChange.fire();
			}
		}
	}

	private _setState(state: CloudProjectAutomationsState): void {
		this._state = state;
		this._onDidChange.fire();
	}
}
