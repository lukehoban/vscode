/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { asRecord, asString } from './cloudProjects.js';
import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import {
	ICloudProjectAutomation,
	ICloudProjectAutomationDetails,
	ICloudProjectAutomationInput,
	ICloudProjectAutomationList,
	ICloudProjectAutomationProposal,
	ICloudProjectAutomationProposalChange,
	ICloudProjectAutomationProposalDetail,
	ICloudProjectAutomationProposalList,
	ICloudProjectAutomationRun,
	ICloudProjectAutomationRunsPage,
	ICloudProjectAutomationStopResult,
	normalizeProposalChange,
	parseCloudProjectAutomation,
	parseCloudProjectAutomationDetails,
	parseCloudProjectAutomationProposal,
	parseCloudProjectAutomationRun,
	parseCloudProjectAutomationStopResult,
	parseCloudProjectAutomationValue,
} from './cloudProjectsAutomationsTypes.js';
import { cloudProjectsPaths } from './cloudProjectsPaths.js';

/** Creating, changing and deleting automations; the service does not offer these yet, so only the sample data does. */
export interface ICloudProjectAutomationAuthoring {
	create(input: ICloudProjectAutomationInput): Promise<ICloudProjectAutomation>;
	update(automation: ICloudProjectAutomation, input: ICloudProjectAutomationInput): Promise<ICloudProjectAutomation>;
	delete(automation: ICloudProjectAutomation): Promise<void>;
}

export interface ICloudProjectAutomationsProvider {
	/** Present only when creating, editing and deleting are supported. */
	readonly authoring: ICloudProjectAutomationAuthoring | undefined;

	/** Lists the automations of every given repository, merged. A repository that cannot be read makes the list partial. */
	listAutomations(repositoryIds: readonly string[]): Promise<ICloudProjectAutomationList>;
	getAutomation(repositoryId: string, automationId: string): Promise<ICloudProjectAutomationDetails>;
	/** Reads the whole run history, following pages until the service reports it is exhausted or the bound is reached. */
	listRuns(repositoryId: string, automationId: string): Promise<ICloudProjectAutomationRunsPage>;
	setEnabled(automation: ICloudProjectAutomation, enabled: boolean, commandId: string): Promise<void>;
	/** Sending the same `requestId` again returns the same run, so it is safe to repeat after an unknown outcome. */
	runNow(automation: ICloudProjectAutomation, requestId: string): Promise<void>;
	stopRun(automation: ICloudProjectAutomation, run: ICloudProjectAutomationRun, commandId: string): Promise<ICloudProjectAutomationStopResult>;
	listProposals(projectId: string): Promise<ICloudProjectAutomationProposalList>;
	getProposal(proposal: ICloudProjectAutomationProposal): Promise<ICloudProjectAutomationProposalDetail>;
	/** Dismissing is safe to send again. Applying is not offered: it is decided on GitHub. */
	dismissProposal(proposal: ICloudProjectAutomationProposal, reason?: string): Promise<void>;
}

const maxPages = 40;
const maxValuePages = 50;

/** A response the gateway did not serve is not data; it is reported as a failure to read. */
function isGatewayMiss(error: unknown): boolean {
	return error instanceof CloudProjectsApiError && (error.code === 'gateway_miss' || error.code === 'upstream_gateway_miss');
}

function isForbidden(error: unknown): boolean {
	return error instanceof CloudProjectsApiError && error.code === 'not_authorized' && error.status === 403;
}

export class CloudProjectAutomationsClient implements ICloudProjectAutomationsProvider {

	readonly authoring = undefined;

	constructor(private readonly _api: CloudProjectsApiClient) { }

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
		});
	}

	async runNow(automation: ICloudProjectAutomation, requestId: string): Promise<void> {
		await this._api.write(cloudProjectsPaths.automationRuns(automation.repositoryId, automation.automationId), {
			requestId,
			expectedRevisionId: automation.revisionId || undefined,
			expectedGeneration: automation.revisionId ? automation.generation : undefined,
		}, { idField: 'requestId' });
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
		const body = asRecord(await this._api.get<unknown>(cloudProjectsPaths.automationProposal(proposal.repositoryId, proposal.proposalId)));
		const comparisonComplete = body?.comparisonComplete === true && body?.comparisonStatus !== 'base_unavailable';
		const changed = asRecord(body?.changes) ?? {};
		const fields = Array.isArray(body?.changedFields) ? body.changedFields.filter((field): field is string => typeof field === 'string') : Object.keys(changed);
		const changes: ICloudProjectAutomationProposalChange[] = [];
		for (const field of fields) {
			const entry = asRecord(changed[field]);
			const change = normalizeProposalChange(
				field,
				await this._readSide(proposal, field, 'before', entry?.before, comparisonComplete),
				await this._readSide(proposal, field, 'after', entry?.after, comparisonComplete),
			);
			if (change) {
				changes.push(change);
			}
		}
		return { proposal: parseCloudProjectAutomationProposal(body) ?? proposal, comparisonComplete, changes };
	}

	/** Joins the pages of a value that did not arrive whole and checks the byte count; an unreadable side is `undefined`. */
	private async _readSide(proposal: ICloudProjectAutomationProposal, field: string, side: 'before' | 'after', value: unknown, comparisonComplete: boolean): Promise<string | undefined> {
		if (value === undefined) {
			return side === 'before' && !comparisonComplete ? undefined : '';
		}
		const first = parseCloudProjectAutomationValue(value);
		if (first.complete) {
			return first.text;
		}
		let joined = first.text ?? '';
		let cursor = first.nextCursor;
		try {
			for (let page = 0; cursor && page < maxValuePages; page++) {
				const body = asRecord(await this._api.get<unknown>(cloudProjectsPaths.automationProposal(proposal.repositoryId, proposal.proposalId, { cursor })));
				const next = parseCloudProjectAutomationValue(asRecord(asRecord(body?.changes)?.[field])?.[side]);
				joined += next.text ?? '';
				if (next.complete) {
					return first.bytes === undefined || new TextEncoder().encode(joined).length === first.bytes ? joined : undefined;
				}
				cursor = next.nextCursor;
			}
		} catch (error) {
			if (!isGatewayMiss(error) && !isForbidden(error)) {
				throw error;
			}
		}
		return undefined;
	}

	async dismissProposal(proposal: ICloudProjectAutomationProposal, reason?: string): Promise<void> {
		await this._api.write(cloudProjectsPaths.automationProposalDismiss(proposal.repositoryId, proposal.proposalId), {
			etag: proposal.etag,
			reason: reason || undefined,
		}, { idField: 'none' });
	}
}
