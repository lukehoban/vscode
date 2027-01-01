/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { asRecord, asString } from './cloudProjects.js';
import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { sanitizeCloudProjectsText } from './cloudProjectsDataModels.js';
import {
	CloudProjectAutomationTrigger,
	ICloudProjectAutomationSaveRequest,
	ICloudProjectTriggerValidation,
	ICloudProjectAutomation,
	ICloudProjectAutomationDetails,
	ICloudProjectAutomationList,
	ICloudProjectAutomationProposal,
	ICloudProjectAutomationProposalChange,
	ICloudProjectAutomationProposalDetail,
	ICloudProjectAutomationProposalList,
	ICloudProjectAutomationModelOption,
	ICloudProjectAutomationSelection,
	ICloudProjectAutomationUsage,
	ICloudProjectAutomationRevision,
	ICloudProjectAutomationRevisionsPage,
	parseCloudProjectAutomationUsage,
	parseCloudProjectAutomationCredentials,
	CloudProjectAutomationCredentialInput,
	ICloudProjectAutomationCredentials,
	parseCloudProjectAutomationRevisions,
	parseCloudProjectAutomationRevision,
	parseCloudProjectAutomationSelection,
	ICloudProjectTriggerCatalogEntry,
	parseCloudProjectAutomationModels,
	parseCloudProjectTriggerCatalog,
	ICloudProjectAutomationRun,
	ICloudProjectAutomationRunOutput,
	ICloudProjectAutomationRunsPage,
	ICloudProjectAutomationStopResult,
	normalizeProposalChange,
	parseCloudProjectAutomation,
	parseCloudProjectAutomationDetails,
	parseCloudProjectAutomationProposal,
	parseCloudProjectAutomationRun,
	parseCloudProjectAutomationRunOutputs,
	parseCloudProjectAutomationStopResult,
	parseCloudProjectAutomationValue,
	verifyCloudProjectAutomationValue,
} from './cloudProjectsAutomationsTypes.js';
import { cloudProjectsPaths } from './cloudProjectsPaths.js';
import { CloudProjectTemplatesClient, ICloudProjectTemplatesProvider } from './cloudProjectsTemplates.js';

/** Creating, changing and deleting automations. */
export interface ICloudProjectAutomationAuthoring {
	/** Creates an automation, or changes `request.automation`. Sending the same request again is safe after an unknown outcome. */
	save(request: ICloudProjectAutomationSaveRequest): Promise<void>;
	/** Deleting again after an unknown outcome is safe. */
	delete(automation: ICloudProjectAutomation): Promise<void>;
	/** Checks triggers with the service and previews when they would start. Absent when only local checks are possible. */
	validateTriggers?(repositoryId: string, triggers: readonly CloudProjectAutomationTrigger[], automationId?: string): Promise<ICloudProjectTriggerValidation>;
	/** The models an automation can use. When this fails the model is left as it is. */
	listModels?(): Promise<readonly ICloudProjectAutomationModelOption[]>;
	/** The events and actions that can start an automation. */
	getTriggerCatalog?(): Promise<readonly ICloudProjectTriggerCatalogEntry[]>;
}

export interface ICloudProjectAutomationsProvider {
	/** Present only when creating, editing and deleting are supported. */
	readonly authoring: ICloudProjectAutomationAuthoring | undefined;

	/** Lists the automations of every given repository, merged. A repository that cannot be read makes the list partial. */
	listAutomations(repositoryIds: readonly string[]): Promise<ICloudProjectAutomationList>;
	/** Which automations belong to the project, as the service decides it. */
	getProjectSelection?(projectId: string): Promise<ICloudProjectAutomationSelection>;
	getAutomation(repositoryId: string, automationId: string): Promise<ICloudProjectAutomationDetails>;
	/** Reads the whole run history, following pages until the service reports it is exhausted or the bound is reached. */
	listRuns(repositoryId: string, automationId: string): Promise<ICloudProjectAutomationRunsPage>;
	setEnabled(automation: ICloudProjectAutomation, enabled: boolean, commandId: string): Promise<void>;
	/** Sending the same `requestId` again returns the same run, so it is safe to repeat after an unknown outcome. */
	runNow(automation: ICloudProjectAutomation, requestId: string, prompt?: string): Promise<void>;
	/** What the automation used over the last `days` days. */
	getUsage(automation: ICloudProjectAutomation, days: number): Promise<ICloudProjectAutomationUsage>;
	/** The history of changes, newest first, a page at a time. */
	listRevisions(automation: ICloudProjectAutomation, cursor?: string): Promise<ICloudProjectAutomationRevisionsPage>;
	getRevision(automation: ICloudProjectAutomation, revisionId: string): Promise<ICloudProjectAutomationRevision>;
	/** What a run produced. Read only when a person expands the run. */
	getRunOutputs?(automation: ICloudProjectAutomation, run: ICloudProjectAutomationRun): Promise<{ readonly outputs: readonly ICloudProjectAutomationRunOutput[]; readonly truncated: boolean }>;
	stopRun(automation: ICloudProjectAutomation, run: ICloudProjectAutomationRun, commandId: string): Promise<ICloudProjectAutomationStopResult>;
	listProposals(projectId: string): Promise<ICloudProjectAutomationProposalList>;
	getProposal(proposal: ICloudProjectAutomationProposal): Promise<ICloudProjectAutomationProposalDetail>;
	/** Dismissing is safe to send again. Applying is not offered: it is decided on GitHub. */
	dismissProposal(proposal: ICloudProjectAutomationProposal, reason?: string): Promise<void>;
	/** Present only when the credentials of an automation can be managed. Reading them is for the owner only. */
	readonly credentials?: ICloudProjectAutomationCredentialsProvider;
	/** Present only when starter templates can be added. */
	readonly templates?: ICloudProjectTemplatesProvider;
}

export interface ICloudProjectAutomationCredentialsProvider {
	list(automation: ICloudProjectAutomation): Promise<ICloudProjectAutomationCredentials>;
	/** A secret is sent once: it is never sent again after an unknown outcome. */
	save(automation: ICloudProjectAutomation, name: string, input: CloudProjectAutomationCredentialInput, commandId: string): Promise<void>;
	remove(automation: ICloudProjectAutomation, name: string, commandId: string): Promise<void>;
}

const maxPages = 40;
/** The most pages of one value, pages of all values of one review, and bytes of one value and of a whole review that are read. */
const maxValuePages = 20;
/** How often a proposal is read again from the start because its base changed. */
const maxBaseChangedReads = 2;
const maxReviewPages = 40;
const maxSideBytes = 1024 * 1024;
const maxReviewBytes = 4 * 1024 * 1024;

interface IReviewBudget {
	pages: number;
	bytes: number;
	truncated: boolean;
}

/** A response the gateway did not serve is not data; it is reported as a failure to read. */
function isGatewayMiss(error: unknown): boolean {
	return error instanceof CloudProjectsApiError && (error.code === 'gateway_miss' || error.code === 'upstream_gateway_miss');
}

function isForbidden(error: unknown): boolean {
	return error instanceof CloudProjectsApiError && error.code === 'not_authorized' && error.status === 403;
}

/** The trigger as the service takes it: one that was read from the service is sent back unchanged. */
function toWireTrigger(trigger: CloudProjectAutomationTrigger): unknown {
	if (trigger.raw !== undefined) {
		return trigger.raw;
	}
	return trigger.kind === 'other' ? trigger.raw : trigger.kind === 'schedule' ? { event: 'cron', cron: trigger.cron } : { ...trigger.filters, event: trigger.event };
}

/** The generation as a precondition header: in quotes, as an entity tag is. */
function quoteGeneration(generation: number): string {
	return `"${generation}"`;
}

/** The tag that ties an automation to its project. It is sent to the service and never shown. */
function projectTag(projectId: string): string {
	return `project:${projectId}`;
}

/**
 * The body of a save. Creating sends the project tag and the enabled flag; changing never sends either,
 * because enabling and tagging have their own paths.
 */
export function buildCloudProjectAutomationSaveBody(request: ICloudProjectAutomationSaveRequest): Record<string, unknown> {
	const { input, automation, original } = request;
	const body: Record<string, unknown> = {
		commandId: request.commandId,
		definitionId: request.definitionId,
		expectedGeneration: automation ? automation.generation : 0,
	};
	const triggers = input.triggers.map(toWireTrigger);
	// A change sends only what differs, so what was not touched keeps its stored value.
	// Everything is compared with the values the form was opened with, so a change made elsewhere meanwhile is not overwritten.
	if (!automation || input.name !== (original?.name ?? automation.name)) {
		body.name = input.name;
	}
	if (!automation || original?.prompt === undefined || input.prompt !== original.prompt) {
		body.prompt = input.prompt;
	}
	if (!automation || JSON.stringify(triggers) !== JSON.stringify((original?.triggers ?? automation.triggers).map(toWireTrigger))) {
		body.triggers = triggers;
	}
	// Without the original values, whatever was chosen is sent.
	const originalModel = automation ? original && (original.modelId ?? '') : '';
	const originalEffort = automation ? original && (original.reasoningEffort ?? '') : '';
	if (input.modelId !== undefined && input.modelId !== originalModel) {
		body.modelId = input.modelId;
		// Clearing the model clears its reasoning effort too.
		body.reasoningEffort = input.modelId === '' ? '' : input.reasoningEffort ?? '';
	} else if (input.reasoningEffort !== undefined && input.reasoningEffort !== originalEffort) {
		body.reasoningEffort = input.reasoningEffort;
	}
	if (!automation) {
		body.tags = request.tags?.length ? request.tags : [projectTag(request.projectId)];
		body.enabled = input.enabled;
	}
	return body;
}

/** The service answers a DELETE that deleted the automation but is still stopping its runs with this code. */
const deleteRunsStillStopping = 'automation_runs_stop_incomplete';
const deleteUnavailable = 'automation_delete_unavailable';

/** The service lists three upcoming times per schedule in one list that is not necessarily sorted; the earliest is the next run. */
export function parseTriggerValidation(value: unknown): ICloudProjectTriggerValidation {
	const record = asRecord(value);
	const candidates = (Array.isArray(record?.next) ? record.next : record?.next === undefined ? [] : [record.next]).flatMap(item => {
		const time = asString(item) ?? asString(asRecord(item)?.at);
		return time && !Number.isNaN(Date.parse(time)) ? [time] : [];
	});
	const next = candidates.reduce<string | undefined>((earliest, time) => earliest === undefined || Date.parse(time) < Date.parse(earliest) ? time : earliest, undefined);
	const warnings = Array.isArray(record?.warnings) ? record.warnings.flatMap(warning => {
		const message = asString(warning) ?? asString(asRecord(warning)?.message);
		return message ? [sanitizeCloudProjectsText(message, 500)] : [];
	}) : [];
	return { next, warnings };
}

export class CloudProjectAutomationsClient implements ICloudProjectAutomationsProvider {

	readonly authoring: ICloudProjectAutomationAuthoring = {
		save: async request => {
			await this._api.write(cloudProjectsPaths.automationsSave(request.automation?.repositoryId ?? request.input.repositoryId), buildCloudProjectAutomationSaveBody(request), {
				method: 'PUT',
				headers: request.automation ? { 'If-Match': quoteGeneration(request.automation.generation) } : undefined,
			});
		},
		delete: async automation => {
			try {
				await this._api.write(cloudProjectsPaths.automation(automation.repositoryId, automation.automationId), {}, {
					method: 'DELETE',
					idField: 'none',
					omitBody: true,
					refusalCodes: [deleteUnavailable],
					headers: { 'If-Match': quoteGeneration(automation.generation) },
				});
			} catch (error) {
				if (error instanceof CloudProjectsApiError && error.code === deleteRunsStillStopping) {
					// It is deleted and some runs are still stopping: the same request has to be sent again.
					throw new CloudProjectsApiError(error.message, error.code, error.status, true);
				}
				if (error instanceof CloudProjectsApiError && error.code === deleteUnavailable) {
					// Nothing was deleted, so this is a refusal and not an unknown outcome.
					throw new CloudProjectsApiError(error.message, error.code, error.status, false);
				}
				throw error;
			}
		},
		validateTriggers: async (repositoryId, triggers, automationId) => parseTriggerValidation(await this._api.write(cloudProjectsPaths.automationTriggerValidation(repositoryId), {
			triggers: triggers.map(toWireTrigger),
			automationId,
		}, { idField: 'none' })),
		listModels: async () => parseCloudProjectAutomationModels(await this._api.get<unknown>(cloudProjectsPaths.copilotModels())),
		getTriggerCatalog: async () => parseCloudProjectTriggerCatalog(await this._api.get<unknown>(cloudProjectsPaths.automationTriggerCatalog())),
	};


	readonly templates: ICloudProjectTemplatesProvider;

	constructor(private readonly _api: CloudProjectsApiClient) {
		this.templates = new CloudProjectTemplatesClient(_api);
	}

	async listAutomations(repositoryIds: readonly string[]): Promise<ICloudProjectAutomationList> {
		const results = await Promise.allSettled(repositoryIds.map(repositoryId => this._listRepository(repositoryId)));
		const automations: ICloudProjectAutomation[] = [];
		let executionEnabled = true;
		let failed = 0;
		let firstError: unknown;
		for (const result of results) {
			if (result.status === 'fulfilled') {
				automations.push(...result.value.automations);
				executionEnabled = executionEnabled && result.value.executionEnabled;
			} else {
				failed++;
				firstError ??= result.reason;
			}
		}
		if (failed && failed === results.length) {
			throw firstError;
		}
		return { automations, partial: failed > 0, executionEnabled };
	}

	private async _listRepository(repositoryId: string): Promise<{ readonly automations: readonly ICloudProjectAutomation[]; readonly executionEnabled: boolean }> {
		const automations: ICloudProjectAutomation[] = [];
		let executionEnabled = true;
		let cursor: string | undefined;
		for (let page = 0; page < maxPages; page++) {
			const body = asRecord(await this._api.get<unknown>(cloudProjectsPaths.automations(repositoryId, { state: 'live', limit: 50, cursor })));
			executionEnabled = body?.executionEnabled !== false && executionEnabled;
			const items = Array.isArray(body?.items) ? body.items : [];
			automations.push(...items.flatMap(item => parseCloudProjectAutomation(item) ?? []));
			cursor = asString(body?.cursor);
			if (!cursor) {
				break;
			}
		}
		return { automations, executionEnabled };
	}

	async getProjectSelection(projectId: string): Promise<ICloudProjectAutomationSelection> {
		return parseCloudProjectAutomationSelection(await this._api.write<unknown>(cloudProjectsPaths.projectSelectorsPreview(projectId), {}, { idField: 'none' }), projectId);
	}

	async getAutomation(repositoryId: string, automationId: string): Promise<ICloudProjectAutomationDetails> {
		const details = parseCloudProjectAutomationDetails(await this._api.get<unknown>(cloudProjectsPaths.automation(repositoryId, automationId)));
		if (!details) {
			throw new CloudProjectsApiError('The service returned an automation that could not be read.', 'invalid_response', undefined, false);
		}
		return details;
	}

	async listRuns(repositoryId: string, automationId: string): Promise<ICloudProjectAutomationRunsPage> {
		const runs: ICloudProjectAutomationRun[] = [];
		let cursor: string | undefined;
		for (let page = 0; page < maxPages; page++) {
			const body = asRecord(await this._api.get<unknown>(cloudProjectsPaths.automationRuns(repositoryId, automationId, { limit: 50, cursor })));
			const items = Array.isArray(body?.items) ? body.items : [];
			runs.push(...items.flatMap(item => parseCloudProjectAutomationRun(item) ?? []));
			cursor = asString(body?.nextCursor);
			// An empty page that still has a cursor is not the end of the history.
			if (body?.exhausted === true || !cursor) {
				return { runs, exhausted: true };
			}
		}
		return { runs, exhausted: false };
	}

	async setEnabled(automation: ICloudProjectAutomation, enabled: boolean, commandId: string): Promise<void> {
		await this._api.write(cloudProjectsPaths.automationEnabled(automation.repositoryId, automation.automationId), {
			commandId,
			expectedGeneration: automation.generation,
			enabled,
		}, { headers: { 'If-Match': quoteGeneration(automation.generation) } });
	}

	async getUsage(automation: ICloudProjectAutomation, days: number): Promise<ICloudProjectAutomationUsage> {
		return parseCloudProjectAutomationUsage(await this._api.get<unknown>(cloudProjectsPaths.automationUsage(automation.repositoryId, automation.automationId, days)));
	}

	async listRevisions(automation: ICloudProjectAutomation, cursor?: string): Promise<ICloudProjectAutomationRevisionsPage> {
		return parseCloudProjectAutomationRevisions(await this._api.get<unknown>(cloudProjectsPaths.automationRevisions(automation.repositoryId, automation.automationId, { limit: 20, cursor })));
	}

	async getRevision(automation: ICloudProjectAutomation, revisionId: string): Promise<ICloudProjectAutomationRevision> {
		return parseCloudProjectAutomationRevision(await this._api.get<unknown>(cloudProjectsPaths.automationRevision(automation.repositoryId, automation.automationId, revisionId)), revisionId);
	}

	async runNow(automation: ICloudProjectAutomation, requestId: string, prompt?: string): Promise<void> {
		await this._api.write(cloudProjectsPaths.automationRuns(automation.repositoryId, automation.automationId), {
			requestId,
			prompt: prompt || undefined,
			expectedRevisionId: automation.revisionId || undefined,
			expectedGeneration: automation.revisionId ? automation.generation : undefined,
		}, { idField: 'requestId' });
	}

	async getRunOutputs(automation: ICloudProjectAutomation, run: ICloudProjectAutomationRun): Promise<{ readonly outputs: readonly ICloudProjectAutomationRunOutput[]; readonly truncated: boolean }> {
		const parsed = parseCloudProjectAutomationRunOutputs(await this._api.get<unknown>(cloudProjectsPaths.automationRunOutputs(automation.repositoryId, run.runId)));
		if (!parsed) {
			throw new CloudProjectsApiError('The outputs could not be read.', 'invalid_response', 200, false);
		}
		return parsed;
	}

	async stopRun(automation: ICloudProjectAutomation, run: ICloudProjectAutomationRun, commandId: string): Promise<ICloudProjectAutomationStopResult> {
		return parseCloudProjectAutomationStopResult(await this._api.write<unknown>(cloudProjectsPaths.automationRunStop(automation.repositoryId, run.runId), {
			commandId,
			definitionId: automation.automationId,
			revisionId: run.revisionId,
			sessionId: run.sessionId,
		}, { returnRejectedBody: true }));
	}

	async listProposals(projectId: string): Promise<ICloudProjectAutomationProposalList> {
		const proposals: ICloudProjectAutomationProposal[] = [];
		let partial = false;
		let cursor: string | undefined;
		for (let page = 0; page < maxPages; page++) {
			const body = asRecord(await this._api.get<unknown>(cloudProjectsPaths.automationProposals(projectId, { state: 'pending', limit: 50, cursor })));
			const items = Array.isArray(body?.items) ? body.items : [];
			proposals.push(...items.flatMap(item => parseCloudProjectAutomationProposal(item) ?? []));
			partial = partial || body?.partial === true;
			cursor = asString(body?.nextCursor);
			// A short or empty page with a cursor is not the end of the list.
			if (body?.exhausted === true || !cursor) {
				return { proposals, partial };
			}
		}
		return { proposals, partial: true };
	}

	async getProposal(proposal: ICloudProjectAutomationProposal): Promise<ICloudProjectAutomationProposalDetail> {
		// When the proposal's base changes while its values are being read, what was read is discarded and read again.
		for (let attempt = 0; ; attempt++) {
			try {
				return await this._readProposal(proposal);
			} catch (error) {
				if (!(error instanceof CloudProjectsApiError) || error.code !== 'proposal_base_changed' || attempt >= maxBaseChangedReads) {
					throw error;
				}
			}
		}
	}

	private async _readProposal(proposal: ICloudProjectAutomationProposal): Promise<ICloudProjectAutomationProposalDetail> {
		const body = asRecord(await this._api.get<unknown>(cloudProjectsPaths.automationProposal(proposal.repositoryId, proposal.proposalId)));
		const comparisonComplete = body?.comparisonComplete === true && body?.comparisonStatus !== 'base_unavailable';
		const changed = asRecord(body?.changes) ?? {};
		const fields = Array.isArray(body?.changedFields) ? body.changedFields.filter((field): field is string => typeof field === 'string') : Object.keys(changed);
		const changes: ICloudProjectAutomationProposalChange[] = [];
		const budget: IReviewBudget = { pages: 0, bytes: 0, truncated: false };
		for (const field of fields) {
			const entry = asRecord(changed[field]);
			const before = await this._readSide(proposal, field, 'before', entry?.before, comparisonComplete, budget);
			const after = await this._readSide(proposal, field, 'after', entry?.after, comparisonComplete, budget);
			const change = normalizeProposalChange(field, before?.text, after?.text, before?.json !== false && after?.json !== false && (before?.json === true || after?.json === true));
			if (change) {
				changes.push(change);
			}
		}
		return { proposal: parseCloudProjectAutomationProposal(body) ?? proposal, comparisonComplete, changes, truncated: budget.truncated };
	}

	/**
	 * Joins the fragments of a value in order and checks the byte count and SHA-256 of the whole before it is used.
	 * The end is a missing `nextCursor`. An unreadable side is `undefined`; `json` tells whether it may be parsed.
	 */
	private async _readSide(proposal: ICloudProjectAutomationProposal, field: string, side: 'before' | 'after', value: unknown, comparisonComplete: boolean, budget: IReviewBudget): Promise<{ readonly text: string; readonly json: boolean | undefined } | undefined> {
		if (value === undefined) {
			return side === 'before' && !comparisonComplete ? undefined : { text: '', json: undefined };
		}
		const first = parseCloudProjectAutomationValue(value);
		if (first.text === undefined && !first.nextCursor) {
			return undefined;
		}
		const fits = (bytes: number) => bytes <= maxSideBytes && budget.bytes + bytes <= maxReviewBytes;
		let joined = first.text ?? '';
		let cursor = first.nextCursor;
		try {
			for (let page = 0; cursor; page++) {
				if (page >= maxValuePages || budget.pages >= maxReviewPages) {
					budget.truncated = true;
					return undefined;
				}
				budget.pages++;
				const body = asRecord(await this._api.get<unknown>(cloudProjectsPaths.automationProposal(proposal.repositoryId, proposal.proposalId, { cursor })));
				const next = parseCloudProjectAutomationValue(asRecord(asRecord(body?.changes)?.[field])?.[side]);
				if (next.text === undefined && !next.nextCursor) {
					return undefined;
				}
				joined += next.text ?? '';
				if (!fits(new TextEncoder().encode(joined).length)) {
					budget.truncated = true;
					return undefined;
				}
				cursor = next.nextCursor;
			}
		} catch (error) {
			if (!isGatewayMiss(error) && !isForbidden(error)) {
				throw error;
			}
			return undefined;
		}
		const size = new TextEncoder().encode(joined).length;
		if (!fits(size)) {
			budget.truncated = true;
			return undefined;
		}
		if (!await verifyCloudProjectAutomationValue(joined, first)) {
			budget.truncated = true;
			return undefined;
		}
		budget.bytes += size;
		return { text: joined, json: first.encoding === undefined ? undefined : first.encoding === 'json' };
	}

	readonly credentials: ICloudProjectAutomationCredentialsProvider = {
		list: async automation => parseCloudProjectAutomationCredentials(await this._api.get<unknown>(cloudProjectsPaths.automationCredentials(automation.repositoryId, automation.automationId))),
		save: async (automation, name, input, commandId) => {
			// retries: 0 keeps the transport from sending a secret again after the answer was lost.
			await this._api.write(cloudProjectsPaths.automationCredential(automation.repositoryId, automation.automationId, name), { commandId, ...input }, { method: 'PUT', retries: 0 });
		},
		remove: async (automation, name, commandId) => {
			await this._api.write(cloudProjectsPaths.automationCredential(automation.repositoryId, automation.automationId, name), { commandId }, { method: 'DELETE' });
		},
	};

	async dismissProposal(proposal: ICloudProjectAutomationProposal, reason?: string): Promise<void> {
		await this._api.write(cloudProjectsPaths.automationProposalDismiss(proposal.repositoryId, proposal.proposalId), {
			etag: proposal.etag,
			reason: reason || undefined,
		}, { idField: 'none' });
	}
}
