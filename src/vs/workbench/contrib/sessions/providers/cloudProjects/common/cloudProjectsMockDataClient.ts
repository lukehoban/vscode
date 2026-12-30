/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { createCloudProjectsCommandId, createCloudProjectsRequestId } from './cloudProjects.js';
import {
	ICloudProjectsDataProvider,
	ICloudProjectsInboxSettleResult,
	ICloudProjectsListActivityOptions,
	ICloudProjectsStopOptions,
	ICloudProjectsVersionedWriteOptions,
	ICloudProjectsWriteRequestOptions,
} from './cloudProjectsDataClient.js';
import {
	filterCoordinatorWorkers,
	ICloudProjectActivityRow,
	ICloudProjectAutomationDetails,
	ICloudProjectAutomationInput,
	ICloudProjectAutomationProposal,
	ICloudProjectAutomationRun,
	ICloudProjectAutomationRunResult,
	ICloudProjectCommandResult,
	ICloudProjectInboxEntry,
	ICloudProjectLibraryItem,
	ICloudProjectMemory,
	ICloudProjectSessionSummary,
	ICloudProjectSettings,
	ICloudProjectsAccountSettings,
	ICloudProjectsEnvironment,
	ICloudProjectsModel,
	ICloudProjectsPage,
	ICloudProjectStopState,
	ICloudProjectsUserGrant,
	ICloudProjectWorkerLimit,
} from './cloudProjectsDataModels.js';
import { ICloudProjectsPageParams } from './cloudProjectsPaths.js';

const mockProjectId = 'project-aster';
const mockCoordinatorSessionId = 'session-coordinator';

function createMockSessions(): ICloudProjectSessionSummary[] {
	return [
		{ sessionId: mockCoordinatorSessionId, projectId: mockProjectId, title: 'Improve keyboard navigation', status: 'waiting', updatedAt: '2025-01-18T16:30:00Z' },
		{ sessionId: 'session-review', projectId: mockProjectId, title: 'Keyboard review', status: 'running', activeTurnId: 'turn-1', parentSessionId: mockCoordinatorSessionId, updatedAt: '2025-01-18T16:22:00Z' },
		{ sessionId: 'session-tests', projectId: mockProjectId, title: 'Run focused tests', status: 'completed', parentSessionId: mockCoordinatorSessionId, updatedAt: '2025-01-18T16:24:00Z' },
		{ sessionId: 'session-old', projectId: mockProjectId, title: 'Old spike', status: 'completed', archived: true, parentSessionId: mockCoordinatorSessionId, updatedAt: '2025-01-10T10:00:00Z' },
		{ sessionId: 'session-other', projectId: 'project-other', title: 'Unrelated coordinator', status: 'waiting', updatedAt: '2025-01-17T10:00:00Z' },
	];
}

function createMockInbox(): ICloudProjectInboxEntry[] {
	return [
		{
			itemId: 'inbox-question', projectId: mockProjectId, sessionId: 'session-review', kind: 'question', state: 'open',
			title: 'Which shortcut scheme should the review follow?', body: 'The editor and the docs describe two schemes.',
			choices: [{ id: 'editor', label: 'Editor scheme' }, { id: 'docs', label: 'Docs scheme' }], actions: [], createdAt: '2025-01-18T16:26:00Z',
		},
		{
			itemId: 'inbox-review', projectId: mockProjectId, sessionId: 'session-tests', kind: 'review', state: 'open',
			title: 'Review the proposed changes', choices: [], createdAt: '2025-01-18T16:27:00Z',
			actions: [{ kind: 'approve', url: 'https://github.com/octo/aster-editor/pull/42' }, { kind: 'merge', url: 'https://github.com/octo/aster-editor/pull/42' }],
		},
		{ itemId: 'inbox-done', projectId: mockProjectId, kind: 'task', state: 'resolved', title: 'Update the changelog', choices: [], actions: [], createdAt: '2025-01-17T09:00:00Z' },
	];
}

function createMockActivity(): ICloudProjectActivityRow[] {
	return [
		{ activityId: 'activity-1', kind: 'worker', text: 'A review worker started.', sessionId: 'session-review', createdAt: '2025-01-18T16:22:00Z', links: [] },
		{
			activityId: 'activity-2', kind: 'pullRequest', text: 'The test worker opened a pull request.', sessionId: 'session-tests', createdAt: '2025-01-18T16:24:00Z',
			links: [{ kind: 'pullRequest', url: 'https://github.com/octo/aster-editor/pull/42', title: 'Improve keyboard navigation', number: 42, repository: 'octo/aster-editor' }],
		},
		{
			activityId: 'activity-3', kind: 'issue', text: 'A related issue was linked.', createdAt: '2025-01-18T16:25:00Z',
			links: [{ kind: 'issue', url: 'https://github.com/octo/aster-editor/issues/7', title: 'Tab order is inconsistent', number: 7, repository: 'octo/aster-editor' }],
		},
	];
}

const mockLibrary: readonly ICloudProjectLibraryItem[] = [
	{ id: 'output-review', kind: 'output', title: 'Keyboard navigation review', url: 'https://github.com/octo/aster-editor/pull/42', createdAt: '2025-01-18T16:25:00Z' },
	{ id: 'artifact-report', kind: 'artifact', title: 'Accessibility report', contentType: 'text/markdown', bytes: 2048, sessionId: 'session-review', createdAt: '2025-01-18T16:28:00Z' },
];

function createMockAutomations(): ICloudProjectAutomationDetails[] {
	return [{ automationId: 'automation-weekly', name: 'Weekly dependency review', enabled: true, schedule: '0 9 * * 1', prompt: 'Review outdated dependencies.', triggers: [{ kind: 'schedule', cron: '0 9 * * 1' }], repositoryIds: ['981234'], lastRunAt: '2025-01-13T09:00:00Z', lastRunStatus: 'succeeded' }];
}

/** A deterministic, stateful in-memory implementation of the data surface for developing and testing views. */
export class CloudProjectsMockDataClient implements ICloudProjectsDataProvider {
	private readonly _sessions = createMockSessions();
	private readonly _inbox = createMockInbox();
	private readonly _automations = createMockAutomations();
	private _proposals: ICloudProjectAutomationProposal[] = [
		{ proposalId: 'proposal-triage', name: 'Daily issue triage', kind: 'create', schedule: '0 8 * * *', triggers: [{ kind: 'schedule', cron: '0 8 * * *' }], prompt: 'Triage new issues.', changes: [], requiresPerson: false },
		{ proposalId: 'proposal-weekly', name: 'Weekly dependency review', kind: 'update', automationId: 'automation-weekly', schedule: '0 9 * * 5', triggers: [{ kind: 'schedule', cron: '0 9 * * 5' }], prompt: 'Review outdated dependencies.', changes: [{ field: 'schedule', before: '0 9 * * 1', after: '0 9 * * 5' }], requiresPerson: false },
	];
	private readonly _runs = new Map<string, ICloudProjectAutomationRun[]>([['automation-weekly', [{ runId: 'run-0', status: 'succeeded', startedAt: '2025-01-13T09:00:00Z', finishedAt: '2025-01-13T09:12:00Z', sessionId: 'session-review', trigger: 'schedule' }]]]);
	private _workerLimit = 3;
	private _memory = 'Prefer small, focused pull requests.';
	private _stopped = false;
	private _account: ICloudProjectsAccountSettings = { defaultModelId: 'model-default', defaultEnvironmentId: 'environment-default' };
	private readonly _autonomy = new Map<string, string>([['981234', 'review'], ['981235', 'review']]);
	private _nextId = 1;

	//#region Workers and sessions

	async listWorkerSessions(projectId: string): Promise<readonly ICloudProjectSessionSummary[]> {
		return this._sessions.filter(session => session.projectId === projectId && session.parentSessionId !== undefined && !session.archived);
	}

	async listCoordinatorWorkers(coordinatorSessionId: string, view: 'active' | 'archived' = 'active'): Promise<readonly ICloudProjectSessionSummary[]> {
		return filterCoordinatorWorkers(await this.listSessionSummaries(view), coordinatorSessionId);
	}

	async listSessionSummaries(view: 'active' | 'archived'): Promise<readonly ICloudProjectSessionSummary[]> {
		return this._sessions.filter(session => !!session.archived === (view === 'archived'));
	}

	async sendSessionMessage(sessionId: string, _message: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectCommandResult> {
		return { commandId: options?.commandId ?? createCloudProjectsCommandId(), status: 'accepted', sessionId, turnId: `turn-${this._nextId++}` };
	}

	async startWorker(coordinatorSessionId: string, prompt: string, _repositoryId?: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectCommandResult> {
		const sessionId = `session-worker-${this._nextId++}`;
		const coordinator = this._sessions.find(session => session.sessionId === coordinatorSessionId);
		this._sessions.push({ sessionId, projectId: coordinator?.projectId, title: prompt.slice(0, 80), status: 'running', activeTurnId: `turn-${this._nextId++}`, parentSessionId: coordinatorSessionId });
		return { commandId: options?.commandId ?? createCloudProjectsCommandId(), status: 'accepted', sessionId };
	}

	async cancelSession(sessionId: string, options?: ICloudProjectsWriteRequestOptions): Promise<ICloudProjectCommandResult> {
		this._update(this._sessions, session => session.sessionId === sessionId, { activeTurnId: undefined, status: 'cancelled' });
		return { commandId: options?.commandId ?? createCloudProjectsCommandId(), status: 'accepted', sessionId };
	}

	async renameSession(sessionId: string, title: string): Promise<void> {
		this._update(this._sessions, session => session.sessionId === sessionId, { title });
	}

	async archiveSession(session: Pick<ICloudProjectSessionSummary, 'sessionId' | 'activeTurnId' | 'status'>): Promise<void> {
		if (session.activeTurnId !== undefined || session.status === 'running') {
			await this.cancelSession(session.sessionId);
		}
		this._update(this._sessions, candidate => candidate.sessionId === session.sessionId, { archived: true });
	}

	async closeSession(sessionId: string): Promise<void> {
		this._update(this._sessions, session => session.sessionId === sessionId, { activeTurnId: undefined, status: 'closed' });
	}

	//#endregion

	//#region Inbox

	async listInboxEntries(projectId?: string, state?: 'open' | 'resolved' | 'snoozed'): Promise<ICloudProjectsPage<ICloudProjectInboxEntry>> {
		return { items: this._inbox.filter(item => (!projectId || item.projectId === projectId) && (!state || item.state === state)) };
	}

	async getInboxEntry(itemId: string): Promise<ICloudProjectInboxEntry | undefined> {
		return this._inbox.find(item => item.itemId === itemId);
	}

	async respondToInboxEntry(itemId: string): Promise<ICloudProjectsInboxSettleResult> {
		return this._settle(itemId, 'resolved');
	}

	async replyToInboxEntry(): Promise<void> { }

	async snoozeInboxEntry(itemId: string, until: string): Promise<ICloudProjectsInboxSettleResult> {
		this._update(this._inbox, item => item.itemId === itemId, { snoozedUntil: until });
		return this._settle(itemId, 'snoozed');
	}

	private _settle(itemId: string, state: ICloudProjectInboxEntry['state']): ICloudProjectsInboxSettleResult {
		this._update(this._inbox, item => item.itemId === itemId, { state });
		return { item: this._inbox.find(item => item.itemId === itemId), settled: true, released: false };
	}

	//#endregion

	//#region Overview and library

	async listActivityPage(_projectId: string, page: ICloudProjectsPageParams = {}): Promise<ICloudProjectsPage<ICloudProjectActivityRow>> {
		const all = createMockActivity();
		const start = page.cursor ? Number(page.cursor) : 0;
		const end = start + (page.limit ?? all.length);
		return { items: all.slice(start, end), nextCursor: end < all.length ? String(end) : undefined };
	}

	async listActivityRows(projectId: string, options: ICloudProjectsListActivityOptions = {}): Promise<readonly ICloudProjectActivityRow[]> {
		const rows: ICloudProjectActivityRow[] = [];
		let cursor: string | undefined;
		do {
			const page = await this.listActivityPage(projectId, { limit: options.limit, cursor });
			rows.push(...page.items);
			cursor = page.nextCursor;
		} while (cursor);
		return options.maxItems !== undefined ? rows.slice(0, options.maxItems) : rows;
	}

	async listLibraryPage(): Promise<ICloudProjectsPage<ICloudProjectLibraryItem>> {
		return { items: mockLibrary };
	}

	//#endregion

	//#region Automations

	async listAutomationDetails(): Promise<readonly ICloudProjectAutomationDetails[]> {
		return this._automations;
	}

	async createAutomation(_projectId: string, input: ICloudProjectAutomationInput): Promise<ICloudProjectAutomationDetails | undefined> {
		const triggers = input.triggers ?? [];
		const schedule = triggers.find(trigger => trigger.kind === 'schedule');
		const automation: ICloudProjectAutomationDetails = { automationId: `automation-${this._nextId++}`, name: input.name, enabled: input.enabled ?? true, schedule: schedule?.kind === 'schedule' ? schedule.cron : undefined, triggers, prompt: input.prompt, repositoryIds: input.repositoryIds ?? [] };
		this._automations.push(automation);
		return automation;
	}

	async updateAutomation(_projectId: string, automationId: string, input: ICloudProjectAutomationInput, _options?: ICloudProjectsVersionedWriteOptions): Promise<ICloudProjectAutomationDetails | undefined> {
		const triggers = input.triggers ?? [];
		const schedule = triggers.find(trigger => trigger.kind === 'schedule');
		this._update(this._automations, automation => automation.automationId === automationId, { name: input.name, schedule: schedule?.kind === 'schedule' ? schedule.cron : undefined, triggers, prompt: input.prompt, repositoryIds: input.repositoryIds ?? [], ...(input.enabled === undefined ? {} : { enabled: input.enabled }) });
		return this._automations.find(automation => automation.automationId === automationId);
	}

	async deleteAutomation(_projectId: string, automationId: string): Promise<void> {
		const index = this._automations.findIndex(automation => automation.automationId === automationId);
		if (index >= 0) {
			this._automations.splice(index, 1);
		}
	}

	async runAutomation(_projectId: string, automationId: string, options?: { readonly requestId?: string }): Promise<ICloudProjectAutomationRunResult> {
		const result = { requestId: options?.requestId ?? createCloudProjectsRequestId(), runId: `run-${this._nextId++}`, status: 'started' };
		const runs = this._runs.get(automationId) ?? [];
		this._runs.set(automationId, [{ runId: result.runId, status: 'running', startedAt: '2025-01-20T10:00:00Z', trigger: 'manual' }, ...runs]);
		return result;
	}

	async listAutomationRuns(_projectId: string, automationId: string): Promise<readonly ICloudProjectAutomationRun[]> {
		return this._runs.get(automationId) ?? [];
	}

	async setAutomationEnabled(_projectId: string, automationId: string, enabled: boolean): Promise<void> {
		this._update(this._automations, automation => automation.automationId === automationId, { enabled });
	}

	async listAutomationProposals(): Promise<readonly ICloudProjectAutomationProposal[]> {
		return this._proposals;
	}

	async resolveAutomationProposal(_projectId: string, proposalId: string, accept: boolean): Promise<void> {
		const proposal = this._proposals.find(candidate => candidate.proposalId === proposalId);
		this._proposals = this._proposals.filter(candidate => candidate !== proposal);
		if (!proposal || !accept) {
			return;
		}
		if (proposal.kind === 'delete') {
			await this.deleteAutomation('', proposal.automationId ?? '');
		} else if (proposal.kind === 'update') {
			this._update(this._automations, automation => automation.automationId === proposal.automationId, { name: proposal.name, schedule: proposal.schedule, triggers: proposal.triggers, prompt: proposal.prompt });
		} else {
			this._automations.push({ automationId: `automation-${this._nextId++}`, name: proposal.name, enabled: true, schedule: proposal.schedule, triggers: proposal.triggers, prompt: proposal.prompt, repositoryIds: [] });
		}
	}

	//#endregion

	//#region Settings

	async getProjectSettings(): Promise<ICloudProjectSettings> {
		return {
			stopped: this._stopped,
			workerLimit: this._workerLimit,
			memory: this._memory,
			repositories: [...this._autonomy].map(([repositoryId, autonomy]) => ({ repositoryId, autonomy })),
		};
	}

	async getWorkerLimit(): Promise<ICloudProjectWorkerLimit> {
		return { workerLimit: this._workerLimit, maxWorkerLimit: 10 };
	}

	async setWorkerLimit(_projectId: string, workerLimit: number): Promise<void> {
		this._workerLimit = workerLimit;
	}

	async getMemory(): Promise<ICloudProjectMemory> {
		return { memory: this._memory };
	}

	async setMemory(_projectId: string, memory: string): Promise<void> {
		this._memory = memory;
	}

	async setRepositoryAutonomy(_projectId: string, repositoryId: string, autonomy: string): Promise<void> {
		this._autonomy.set(repositoryId, autonomy);
	}

	async getStopState(): Promise<ICloudProjectStopState> {
		return { stopped: this._stopped };
	}

	async stopProject(_projectId: string, options: ICloudProjectsStopOptions = {}): Promise<void> {
		for (const sessionId of options.runningSessionIds ?? []) {
			await this.cancelSession(sessionId);
		}
		this._stopped = true;
	}

	async resumeProject(): Promise<void> {
		this._stopped = false;
	}

	async getAccountSettings(): Promise<ICloudProjectsAccountSettings> {
		return this._account;
	}

	async setAccountSettings(settings: Omit<ICloudProjectsAccountSettings, 'version'>): Promise<void> {
		this._account = { ...this._account, ...settings };
	}

	//#endregion

	//#region Account

	async getUserGrant(): Promise<ICloudProjectsUserGrant> {
		return { granted: true, scopes: ['repo'] };
	}

	async listEnvironments(): Promise<readonly ICloudProjectsEnvironment[]> {
		return [{ environmentId: 'environment-default', name: 'Default environment' }];
	}

	async listCopilotModels(): Promise<readonly ICloudProjectsModel[]> {
		return [{ modelId: 'model-default', name: 'Default model' }, { modelId: 'model-fast', name: 'Fast model' }];
	}

	//#endregion

	private _update<T>(items: T[], match: (item: T) => boolean, patch: Partial<T>): void {
		const index = items.findIndex(match);
		if (index >= 0) {
			items[index] = { ...items[index], ...patch };
		}
	}
}
