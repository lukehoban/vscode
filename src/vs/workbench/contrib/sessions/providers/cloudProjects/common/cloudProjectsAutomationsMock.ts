/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { getAutomationKey, validateCloudProjectCron } from './cloudProjectsAutomationsModel.js';
import { CloudProjectTemplatesMock, ICloudProjectTemplatesProvider } from './cloudProjectsTemplates.js';
import { ICloudProjectAutomationAuthoring, ICloudProjectAutomationsProvider } from './cloudProjectsAutomationsClient.js';
import {
	ICloudProjectAutomation,
	ICloudProjectAutomationDetails,
	ICloudProjectAutomationInput,
	ICloudProjectAutomationList,
	ICloudProjectAutomationProposal,
	ICloudProjectAutomationProposalDetail,
	ICloudProjectAutomationProposalList,
	ICloudProjectAutomationRun,
	ICloudProjectAutomationRunOutput,
	ICloudProjectAutomationRunsPage,
	ICloudProjectAutomationStopResult,
	ICloudProjectAutomationSelection,
	ICloudProjectAutomationUsage,
	ICloudProjectAutomationRevision,
	ICloudProjectAutomationRevisionsPage,
	ICloudProjectAutomationCredentials,
	CloudProjectAutomationCredentialInput,
} from './cloudProjectsAutomationsTypes.js';

interface IMockAutomation {
	automation: ICloudProjectAutomation;
	prompt: string;
	reasoningEffort?: string;
	runs: ICloudProjectAutomationRun[];
}

function conflict(): CloudProjectsApiError {
	return new CloudProjectsApiError('The automation changed since it was read.', 'automation_generation_conflict', 409, false);
}

/** A stateful, in-memory automations service that answers with the same shapes as the real one. */
export class CloudProjectAutomationsMock implements ICloudProjectAutomationsProvider {

	readonly templates: ICloudProjectTemplatesProvider = new CloudProjectTemplatesMock((template, repository, enable) => {
		const automationId = `automation-${template.id}-${repository.repositoryId}`;
		this._automations.push({
			automation: {
				repositoryId: repository.repositoryId, automationId, name: template.title, enabled: enable, generation: 1, revisionId: 'revision-1',
				triggers: [{ kind: 'schedule', cron: '0 9 * * 1' }], activeRuns: { running: 0, queued: 0, complete: true }, tags: [],
			},
			prompt: template.description,
			runs: [],
		});
	});
	private readonly _automations: IMockAutomation[];
	private _proposals: ICloudProjectAutomationProposal[];
	private readonly _lastScheduled: string;
	private readonly _nextScheduled: string;

	/** @param _now The clock the sample dates are relative to. */
	constructor(private readonly _now: () => number = Date.now) {
		const day = 24 * 60 * 60 * 1000;
		const now = new Date(this._now());
		const monday = Date.UTC(now.getUTCFullYear(), now.getUTCMonth(), now.getUTCDate(), 9) - ((now.getUTCDay() + 6) % 7) * day;
		const last = monday > now.getTime() ? monday - 7 * day : monday;
		this._lastScheduled = new Date(last).toISOString();
		this._nextScheduled = new Date(last + 7 * day).toISOString();
		const lastEnded = new Date(last + 5 * 60 * 1000).toISOString();
		this._automations = [{
			automation: {
				repositoryId: '981234', automationId: 'automation-weekly', name: 'Weekly dependency review', enabled: true, generation: 1, revisionId: 'revision-1',
				triggers: [{ kind: 'schedule', cron: '0 9 * * 1' }], activeRuns: { running: 0, queued: 0, complete: true }, tags: ['maintenance'],
				lastRun: { state: 'completed', outcome: 'completed', source: 'cron', createdAt: this._lastScheduled, updatedAt: lastEnded },
			},
			prompt: 'Review outdated dependencies.',
			runs: [{ runId: 'run-1', automationId: 'automation-weekly', revisionId: 'revision-1', sessionId: 'session-1', state: 'completed', outcome: 'completed', origin: 'cron', createdAt: this._lastScheduled, updatedAt: lastEnded }],
		}];
		this._proposals = [{
			proposalId: 'proposal-triage', repositoryId: '981234', automationId: '', name: 'Daily issue triage', reason: 'Issues are piling up without labels.',
			state: 'pending', etag: '"etag-1"', isNew: true,
		}, {
			proposalId: 'proposal-weekly', repositoryId: '981234', automationId: 'automation-weekly', name: 'Weekly dependency review', reason: 'Run on weekdays instead.',
			state: 'pending', etag: '"etag-2"', isNew: false, gate: { state: 'observing', metricName: 'Open dependency pull requests' },
		}];
	}

	executionEnabled = true;

	/** The command ids already applied, so that sending a command again changes nothing. */
	private readonly _appliedCommands = new Set<string>();

	readonly authoring: ICloudProjectAutomationAuthoring = {
		save: async request => {
			if (this._appliedCommands.has(request.commandId)) {
				return;
			}
			if (request.automation) {
				const entry = this._find(request.definitionId);
				if (entry.automation.generation !== request.automation.generation) {
					throw conflict();
				}
				entry.automation = this._toAutomation(request.definitionId, request.input, entry.automation.generation + 1, entry.automation);
				entry.prompt = request.input.prompt;
				entry.reasoningEffort = request.input.modelId === '' ? undefined : request.input.reasoningEffort ?? entry.reasoningEffort;
			} else {
				this._automations.push({ automation: this._toAutomation(request.definitionId, request.input, 1), prompt: request.input.prompt, reasoningEffort: request.input.modelId ? request.input.reasoningEffort : undefined, runs: [] });
			}
			this._appliedCommands.add(request.commandId);
		},
		delete: async automation => {
			const entry = this._find(automation.automationId);
			if (entry.automation.generation !== automation.generation) {
				throw conflict();
			}
			this._automations.splice(this._automations.indexOf(entry), 1);
		},
		validateTriggers: async (_repositoryId, triggers) => {
			const invalid = triggers.find(trigger => trigger.kind === 'schedule' && validateCloudProjectCron(trigger.cron));
			if (invalid?.kind === 'schedule') {
				throw new CloudProjectsApiError(validateCloudProjectCron(invalid.cron) ?? '', 'invalid_trigger', 400, false);
			}
			return { next: triggers.some(trigger => trigger.kind === 'schedule') ? this._nextScheduled : undefined, warnings: [] };
		},
		listModels: async () => [
			{ id: 'model-fast', name: 'Fast Model', reasoningEfforts: [] },
			{ id: 'model-deep', name: 'Deep Model', reasoningEfforts: ['low', 'medium', 'high'] },
		],
		getTriggerCatalog: async () => [
			{ event: 'issues', label: 'Issues', actions: ['opened', 'labeled'], conclusions: new Map() },
			{ event: 'pull_request', label: 'Pull requests', actions: ['opened', 'closed'], conclusions: new Map() },
			{ event: 'workflow_run', label: 'Workflow runs', actions: ['completed'], conclusions: new Map([['workflow_run.completed', ['success', 'failure', 'cancelled']]]) },
		],
	};

	private _toAutomation(automationId: string, input: ICloudProjectAutomationInput, generation: number, previous?: ICloudProjectAutomation): ICloudProjectAutomation {
		return {
			repositoryId: input.repositoryId, automationId, name: input.name, enabled: previous ? previous.enabled : input.enabled, generation, revisionId: `revision-${generation}`,
			triggers: input.triggers, activeRuns: previous?.activeRuns ?? { running: 0, queued: 0, complete: true }, lastRun: previous?.lastRun, tags: previous?.tags ?? [],
			modelId: input.modelId === undefined ? previous?.modelId : input.modelId || undefined,
		};
	}

	private _find(automationId: string): IMockAutomation {
		const entry = this._automations.find(candidate => candidate.automation.automationId === automationId);
		if (!entry) {
			throw new CloudProjectsApiError('The automation was not found.', 'not_found', 404, false);
		}
		return entry;
	}

	async listAutomations(repositoryIds: readonly string[]): Promise<ICloudProjectAutomationList> {
		return {
			automations: this._automations.map(entry => entry.automation).filter(automation => repositoryIds.includes(automation.repositoryId)),
			partial: false,
			executionEnabled: this.executionEnabled,
		};
	}

	async getProjectSelection(_projectId: string): Promise<ICloudProjectAutomationSelection> {
		return { members: new Set(this._automations.map(entry => getAutomationKey(entry.automation))), partial: false, tags: [], includesProjectTag: true };
	}

	async getAutomation(_repositoryId: string, automationId: string): Promise<ICloudProjectAutomationDetails> {
		const entry = this._find(automationId);
		return { automation: entry.automation, prompt: entry.prompt, modelId: entry.automation.modelId, reasoningEffort: entry.reasoningEffort, scheduleStartsAt: entry.automation.enabled ? this._nextScheduled : undefined, executionEnabled: this.executionEnabled };
	}

	async listRuns(_repositoryId: string, automationId: string): Promise<ICloudProjectAutomationRunsPage> {
		return { runs: this._find(automationId).runs, exhausted: true };
	}

	async getRunOutputs(_automation: ICloudProjectAutomation, run: ICloudProjectAutomationRun): Promise<{ readonly outputs: readonly ICloudProjectAutomationRunOutput[]; readonly truncated: boolean }> {
		return { outputs: run.runId === 'run-1' ? [{ kind: 'pull_request', title: 'Update dependencies', url: 'https://github.com/example/repository/pull/1' }] : [], truncated: false };
	}

	async setEnabled(automation: ICloudProjectAutomation, enabled: boolean): Promise<void> {
		const entry = this._find(automation.automationId);
		if (entry.automation.generation !== automation.generation) {
			throw conflict();
		}
		entry.automation = { ...entry.automation, enabled, generation: entry.automation.generation + 1 };
	}

	/** The credentials per automation. A secret keeps no value, as with the real service. */
	private readonly _credentialsByAutomation = new Map<string, ICloudProjectAutomationCredentials['items'][number][]>();

	readonly credentials = {
		list: async (automation: ICloudProjectAutomation): Promise<ICloudProjectAutomationCredentials> => ({
			items: this._credentialsByAutomation.get(automation.automationId) ?? [],
			oidcSubject: `repo:example/${automation.repositoryId}:automation:${automation.automationId}`,
		}),
		save: async (automation: ICloudProjectAutomation, name: string, input: CloudProjectAutomationCredentialInput, commandId: string): Promise<void> => {
			if (this._appliedCommands.has(commandId)) {
				return;
			}
			const items = this._credentialsByAutomation.get(automation.automationId) ?? [];
			if (items.length >= 8 && !items.some(item => item.name === name)) {
				throw new CloudProjectsApiError('Too many credentials.', 'automation_credential_limit', 409, false);
			}
			this._appliedCommands.add(commandId);
			const now = new Date().toISOString();
			const previous = items.find(item => item.name === name);
			this._credentialsByAutomation.set(automation.automationId, [...items.filter(item => item.name !== name), {
				name, kind: input.kind, audience: input.kind === 'oidc' ? input.audience : undefined, configured: true, available: true, createdAt: previous?.createdAt ?? now, updatedAt: now,
			}]);
		},
		remove: async (automation: ICloudProjectAutomation, name: string, commandId: string): Promise<void> => {
			this._appliedCommands.add(commandId);
			this._credentialsByAutomation.set(automation.automationId, (this._credentialsByAutomation.get(automation.automationId) ?? []).filter(item => item.name !== name));
		},
	};

	async getUsage(automation: ICloudProjectAutomation, _days: number): Promise<ICloudProjectAutomationUsage> {
		const entry = this._find(automation.automationId);
		return { runs: entry.runs.length, inputTokens: 120_000 * entry.runs.length, cacheReadTokens: 40_000 * entry.runs.length, outputTokens: 9_000 * entry.runs.length, aiCreditsNano: 250_000_000 * entry.runs.length, atLeast: false };
	}

	async listRevisions(automation: ICloudProjectAutomation, cursor?: string): Promise<ICloudProjectAutomationRevisionsPage> {
		const entry = this._find(automation.automationId);
		const generation = entry.automation.generation;
		const all = Array.from({ length: generation }, (_, index) => generation - index).map(number => ({ revisionId: `revision-${number}`, baseRevisionId: number > 1 ? `revision-${number - 1}` : undefined, createdAt: new Date(this._now() - (generation - number + 1) * 24 * 60 * 60 * 1000).toISOString(), changedFields: number > 1 ? ['prompt'] : ['name', 'prompt', 'enabled'], fieldsKnown: true, tagsChanged: false }));
		const start = cursor ? Number(cursor) : 0;
		const page = all.slice(start, start + 2);
		return { revisions: page, nextCursor: start + 2 < all.length ? String(start + 2) : undefined, partial: false };
	}

	async getRevision(automation: ICloudProjectAutomation, revisionId: string): Promise<ICloudProjectAutomationRevision> {
		const entry = this._find(automation.automationId);
		return { revisionId, prompt: entry.prompt, triggers: entry.automation.triggers };
	}

	async runNow(automation: ICloudProjectAutomation, requestId: string, _prompt?: string): Promise<void> {
		const entry = this._find(automation.automationId);
		if (entry.runs.some(run => run.runId === `run-${requestId}`)) {
			return;
		}
		if (entry.automation.generation !== automation.generation) {
			throw conflict();
		}
		const run: ICloudProjectAutomationRun = {
			runId: `run-${requestId}`, automationId: automation.automationId, revisionId: entry.automation.revisionId, sessionId: `session-${requestId}`,
			state: 'running', origin: 'manual', createdAt: new Date().toISOString(), updatedAt: new Date().toISOString(),
		};
		entry.runs = [run, ...entry.runs];
		entry.automation = { ...entry.automation, activeRuns: { ...entry.automation.activeRuns, running: entry.automation.activeRuns.running + 1 }, lastRun: { state: 'running', source: 'manual', createdAt: run.createdAt, updatedAt: run.updatedAt } };
	}

	async stopRun(automation: ICloudProjectAutomation, run: ICloudProjectAutomationRun): Promise<ICloudProjectAutomationStopResult> {
		const entry = this._find(automation.automationId);
		entry.runs = entry.runs.map(candidate => candidate.runId === run.runId ? { ...candidate, state: 'completed', outcome: 'cancelled' } : candidate);
		entry.automation = { ...entry.automation, activeRuns: { ...entry.automation.activeRuns, running: Math.max(0, entry.automation.activeRuns.running - 1) }, lastRun: { state: 'completed', outcome: 'cancelled', source: 'manual' } };
		return { status: 'completed', phase: 'settled' };
	}

	async listProposals(): Promise<ICloudProjectAutomationProposalList> {
		return { proposals: this._proposals, partial: false };
	}

	async getProposal(proposal: ICloudProjectAutomationProposal): Promise<ICloudProjectAutomationProposalDetail> {
		const current = this._automations.find(entry => entry.automation.automationId === proposal.automationId);
		return {
			proposal,
			comparisonComplete: true,
			changes: proposal.isNew
				? [{ field: 'name', before: '', after: proposal.name }, { field: 'prompt', before: '', after: 'Triage new issues.' }]
				: [{ field: 'triggers', before: current?.automation.triggers.map(trigger => trigger.kind === 'schedule' ? trigger.cron : trigger.kind === 'event' ? trigger.event : '').join(', ') ?? '', after: '0 9 * * 1-5' }],
		};
	}

	async dismissProposal(proposal: ICloudProjectAutomationProposal): Promise<void> {
		this._proposals = this._proposals.filter(candidate => candidate.proposalId !== proposal.proposalId);
	}
}
