/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { createCloudProjectsCommandId } from './cloudProjects.js';
import {
	ICloudProjectsCancelOptions,
	ICloudProjectsAccountUpdate,
	ICloudProjectsAutonomyChange,
	ICloudProjectsDataProvider,
	ICloudProjectsInboxSettleResult,
	ICloudProjectsStopOptions,
	ICloudProjectsWriteRequestOptions,
} from './cloudProjectsDataClient.js';
import { ICloudProjectConnector, ICloudProjectConnectorChange, ICloudProjectSystemAgent, ICloudProjectSystemAgents } from './cloudProjectsAgentsConnectorsModels.js';
import {
	filterCoordinatorWorkers,
	ICloudProjectCommandResult,
	ICloudProjectInboxEntry,
	ICloudProjectMemory,
	ICloudProjectRunning,
	ICloudProjectSessionClose,
	ICloudProjectSessionSummary,
	ICloudProjectSettings,
	ICloudProjectsAccountSettings,
	ICloudProjectsInboxSummary,
	ICloudProjectsEnvironments,
	ICloudProjectsModel,
	ICloudProjectsPage,
	ICloudProjectStopState,
	ICloudProjectsUserGrant,
	ICloudProjectWorkerLimit,
	parseCloudProjectSettings,
} from './cloudProjectsDataModels.js';

const mockProjectId = 'project-aster';
const mockCoordinatorSessionId = 'session-coordinator';

/** An ISO time the given number of minutes before `now`, so sample data always reads as recent. */
function minutesAgo(now: number, minutes: number): string {
	return new Date(now - minutes * 60_000).toISOString();
}

function createMockSessions(now: number): ICloudProjectSessionSummary[] {
	return [
		{ sessionId: mockCoordinatorSessionId, projectId: mockProjectId, title: 'Improve keyboard navigation', status: 'waiting', updatedAt: minutesAgo(now, 30) },
		{ sessionId: 'session-review', projectId: mockProjectId, title: 'Keyboard review', status: 'running', activeTurnId: 'turn-1', parentSessionId: mockCoordinatorSessionId, updatedAt: minutesAgo(now, 38) },
		{ sessionId: 'session-tests', projectId: mockProjectId, title: 'Run focused tests', status: 'completed', parentSessionId: mockCoordinatorSessionId, updatedAt: minutesAgo(now, 36) },
		{ sessionId: 'session-old', projectId: mockProjectId, title: 'Old spike', status: 'completed', archived: true, parentSessionId: mockCoordinatorSessionId, updatedAt: minutesAgo(now, 10080) },
		{ sessionId: 'session-other', projectId: 'project-other', title: 'Unrelated coordinator', status: 'waiting', updatedAt: minutesAgo(now, 1200) },
	];
}

function createMockInbox(now: number): ICloudProjectInboxEntry[] {
	return [
		{
			itemId: 'inbox-question', projectId: mockProjectId, sessionId: 'session-review', kind: 'question', state: 'open',
			title: 'Which shortcut scheme should the review follow?', body: 'The editor and the docs describe two schemes.',
			requestId: 'request-scheme', source: 'session_question',
			questions: [{ id: 'scheme', kind: 'single-select', required: true, text: 'Which shortcut scheme should the review follow?', choices: [{ id: 'editor', label: 'Editor scheme' }, { id: 'docs', label: 'Docs scheme' }], multiple: false, allowFreeformInput: false }],
			choices: [{ id: 'editor', label: 'Editor scheme' }, { id: 'docs', label: 'Docs scheme' }], requestTextComplete: false, answerable: true, actions: [], createdAt: minutesAgo(now, 34),
		},
		{
			itemId: 'inbox-review', projectId: mockProjectId, sessionId: 'session-tests', kind: 'review', state: 'open',
			title: 'Review the proposed changes', requestId: 'request-review', source: 'session_review', questions: [], choices: [], requestTextComplete: false, answerable: false, createdAt: minutesAgo(now, 33),
			actions: [{ kind: 'approve', url: 'https://github.com/octo/aster-editor/pull/42' }, { kind: 'merge', url: 'https://github.com/octo/aster-editor/pull/42' }],
		},
		{ itemId: 'inbox-done', projectId: mockProjectId, kind: 'task', state: 'resolved', title: 'Update the changelog', questions: [], choices: [], requestTextComplete: false, answerable: false, actions: [], createdAt: minutesAgo(now, 1260) },
	];
}

/** A deterministic, stateful in-memory implementation of the data surface for developing and testing views. */
export class CloudProjectsMockDataClient implements ICloudProjectsDataProvider {
	private readonly _now = Date.now();
	private readonly _sessions = createMockSessions(this._now);
	private readonly _inbox = createMockInbox(this._now);
	private _workerLimit: number | undefined = 3;
	private _memory = 'Prefer small, focused pull requests.';
	private _stopped = false;
	private _account: ICloudProjectsAccountSettings = { status: 'ready', autonomy: 'L3', dailyWorkerCap: 20, needsYouCap: 10, etag: 'account-1' };
	private _projectAutonomy: { autonomy?: string; factoryAutonomy?: string } = { autonomy: 'L2', factoryAutonomy: 'propose' };
	private _enabledEnvironments = ['environment-default'];
	private _environmentsGeneration = 1;
	private readonly _repositoryFactory = new Map<string, string>();
	private _settingsVersion = 1;
	private readonly _autonomy = new Map<string, string>([['981234', 'L2'], ['981235', 'L3']]);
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

	async cancelSession(sessionId: string, options?: ICloudProjectsCancelOptions): Promise<ICloudProjectCommandResult> {
		const running = this._sessions.some(session => session.sessionId === sessionId && session.activeTurnId !== undefined);
		this._update(this._sessions, session => session.sessionId === sessionId, { activeTurnId: undefined, status: 'cancelled' });
		return { commandId: options?.commandId ?? createCloudProjectsCommandId(), status: running ? 'applied' : 'no_active_turn', sessionId };
	}

	async renameSession(sessionId: string, title: string): Promise<void> {
		this._update(this._sessions, session => session.sessionId === sessionId, { title });
	}

	async archiveSession(session: Pick<ICloudProjectSessionSummary, 'sessionId' | 'activeTurnId' | 'status'>): Promise<void> {
		if (session.activeTurnId !== undefined || session.status === 'running') {
			await this.cancelSession(session.sessionId, { turnId: session.activeTurnId });
		}
		this._update(this._sessions, candidate => candidate.sessionId === session.sessionId, { archived: true });
	}

	async closeSession(sessionId: string): Promise<ICloudProjectSessionClose> {
		this._update(this._sessions, session => session.sessionId === sessionId, { archived: true, activeTurnId: undefined, status: 'cancelled' });
		return { archived: true, releasedCount: 0 };
	}

	async unarchiveSession(sessionId: string): Promise<void> {
		this._update(this._sessions, session => session.sessionId === sessionId, { archived: false });
	}

	//#endregion

	//#region Inbox

	async getInboxSummary(): Promise<ICloudProjectsInboxSummary> {
		const projectIds = [...new Set(this._inbox.flatMap(item => item.projectId ? [item.projectId] : []))];
		return {
			projects: projectIds.map(projectId => ({
				projectId,
				open: this._inbox.filter(item => item.projectId === projectId && item.state === 'open').length,
				snoozed: this._inbox.filter(item => item.projectId === projectId && item.state === 'snoozed').length,
				version: `${this._inbox.filter(item => item.projectId === projectId).map(item => item.state).join(',')}`,
			})),
		};
	}

	async listInboxEntries(projectId: string, state: 'open' | 'resolved' | 'snoozed'): Promise<ICloudProjectsPage<ICloudProjectInboxEntry>> {
		return { items: this._inbox.filter(item => item.projectId === projectId && item.state === state) };
	}

	async getInboxEntry(itemId: string): Promise<ICloudProjectInboxEntry | undefined> {
		return this._inbox.find(item => item.itemId === itemId);
	}

	async respondToInboxEntry(itemId: string): Promise<ICloudProjectsInboxSettleResult> {
		return this._settle(itemId, 'resolved');
	}

	async replyToInboxEntry(): Promise<void> { }

	async snoozeInboxEntry(itemId: string, until: string | null): Promise<ICloudProjectsInboxSettleResult> {
		this._update(this._inbox, item => item.itemId === itemId, { snoozedUntil: until ?? undefined });
		return this._settle(itemId, until === null ? 'open' : 'snoozed');
	}

	private _settle(itemId: string, state: ICloudProjectInboxEntry['state']): ICloudProjectsInboxSettleResult {
		this._update(this._inbox, item => item.itemId === itemId, { state });
		return { item: this._inbox.find(item => item.itemId === itemId), settled: true, released: false };
	}

	//#endregion

	//#region Settings

	/** Answers in the shape the service uses (values nested under `project`, `override` and `effective`) and reads it back with the real parser. */
	async getProjectSettings(): Promise<ICloudProjectSettings> {
		const projectEffective = { autonomy: this._projectAutonomy.autonomy ?? 'L3', factoryAutonomy: this._projectAutonomy.factoryAutonomy ?? 'propose' };
		return parseCloudProjectSettings({
			stopped: this._stopped,
			workerLimit: this._workerLimit,
			memory: this._memory,
			project: { ...this._projectAutonomy, effective: projectEffective, etag: `project-${this._settingsVersion}` },
			// The service sends an empty etag for a repository that has never had a value of its own.
			repositories: [...new Set(['981234', '981235', ...this._autonomy.keys(), ...this._repositoryFactory.keys()])].map(repositoryId => {
				const autonomy = this._autonomy.get(repositoryId);
				const factoryAutonomy = this._repositoryFactory.get(repositoryId);
				const hasOverride = autonomy !== undefined || factoryAutonomy !== undefined;
				return {
					repositoryId,
					override: hasOverride ? { autonomy, factoryAutonomy } : null,
					effective: { autonomy: autonomy ?? projectEffective.autonomy, factoryAutonomy: factoryAutonomy ?? projectEffective.factoryAutonomy },
					etag: hasOverride ? `repository-${repositoryId}-${this._settingsVersion}` : '',
				};
			}),
		});
	}

	async getWorkerLimit(): Promise<ICloudProjectWorkerLimit> {
		return { workerLimit: this._workerLimit, maxWorkerLimit: 10 };
	}

	async setWorkerLimit(_projectId: string, workerLimit: number | null): Promise<void> {
		this._workerLimit = workerLimit ?? undefined;
	}

	async getMemory(): Promise<ICloudProjectMemory> {
		return { memory: this._memory, maxBytes: 8192, updatedBy: 'owner' };
	}

	async getRunning(): Promise<ICloudProjectRunning> {
		return { running: this._sessions.filter(session => session.status === 'running').length, limit: this._workerLimit, partial: false };
	}

	async setMemory(_projectId: string, memory: string): Promise<void> {
		this._memory = memory;
	}

	async setProjectAutonomy(_projectId: string, change: ICloudProjectsAutonomyChange): Promise<void> {
		this._settingsVersion++;
		this._projectAutonomy = {
			autonomy: change.autonomy === undefined ? this._projectAutonomy.autonomy : change.autonomy ?? undefined,
			factoryAutonomy: change.factoryAutonomy === undefined ? this._projectAutonomy.factoryAutonomy : change.factoryAutonomy ?? undefined,
		};
	}

	async setRepositoryAutonomy(_projectId: string, repositoryId: string, change: ICloudProjectsAutonomyChange): Promise<void> {
		this._settingsVersion++;
		for (const [map, value] of [[this._autonomy, change.autonomy], [this._repositoryFactory, change.factoryAutonomy]] as const) {
			if (value) {
				map.set(repositoryId, value);
			} else if (value === null) {
				map.delete(repositoryId);
			}
		}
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

	async setAccountSettings(settings: ICloudProjectsAccountUpdate): Promise<void> {
		this._account = { status: 'ready', ...settings, etag: `account-${Number(this._account.etag?.split('-')[1] ?? 0) + 1}` };
	}

	//#endregion

	//#region Account

	async getUserGrant(): Promise<ICloudProjectsUserGrant> {
		return { state: 'authenticated', granted: true, scopes: ['repo'] };
	}

	async listEnvironments(): Promise<ICloudProjectsEnvironments> {
		const names: Readonly<Record<string, string>> = { 'environment-default': 'Default environment', 'environment-gpu': 'GPU environment' };
		return {
			generation: this._environmentsGeneration,
			environments: Object.keys(names).map(environmentId => ({ environmentId, name: names[environmentId], enabled: this._enabledEnvironments.includes(environmentId), kind: environmentId === 'environment-gpu' ? 'user-codespace' : 'user-local', status: environmentId === 'environment-gpu' ? 'waking' : 'online' })),
		};
	}

	async setEnabledEnvironments(ids: readonly string[], expectedGeneration: number): Promise<void> {
		if (expectedGeneration !== this._environmentsGeneration) {
			throw new CloudProjectsApiError('The environments changed.', 'conflict', 409, false);
		}
		this._enabledEnvironments = [...ids];
		this._environmentsGeneration++;
	}

	//#region Built-in agents and connectors

	private _agents: ICloudProjectSystemAgent[] = [
		{ role: 'reviewer', name: 'Reviewer', description: 'Reviews changes before they merge.', enabled: true, prompt: 'Review changes for correctness and clarity.', customized: false, revisionId: 'a1' },
		{ role: 'triage', name: 'Triage', description: 'Sorts new work for the project.', enabled: false, prompt: 'Sort new work by urgency.', customized: true, revisionId: 'b1' },
	];
	private _connectors: ICloudProjectConnector[] = [
		{ name: 'chat', displayName: 'Team chat', description: 'Post updates to a chat workspace.', connected: false },
		{ name: 'tracker', displayName: 'Issue tracker', description: 'Link work to tracked issues.', connected: true },
	];

	async listSystemAgents(_projectId: string): Promise<ICloudProjectSystemAgents> {
		return { agents: this._agents.map(agent => ({ ...agent })), maxPromptBytes: 24000 };
	}

	async saveSystemAgent(_projectId: string, role: string, change: { readonly prompt: string } | { readonly enabled: boolean }, options: { readonly revisionId: string }): Promise<void> {
		const index = this._agents.findIndex(agent => agent.role === role);
		if (index < 0) {
			throw new CloudProjectsApiError('Not found', 'not_found', 404, false);
		}
		if (this._agents[index].revisionId !== options.revisionId) {
			throw new CloudProjectsApiError('The agent changed.', 'revision_conflict', 409, false);
		}
		this._agents[index] = { ...this._agents[index], ...change, ...(typeof (change as { prompt?: string }).prompt === 'string' ? { customized: true } : {}), revisionId: `${this._agents[index].revisionId}'` };
	}

	async restoreSystemAgent(_projectId: string, role: string): Promise<void> {
		this._agents = this._agents.map(agent => agent.role === role ? { ...agent, prompt: 'The default instructions.', customized: false, revisionId: `${agent.revisionId}'` } : agent);
	}

	async listConnectors(): Promise<readonly ICloudProjectConnector[]> {
		return this._connectors.map(connector => ({ ...connector }));
	}

	async connectConnector(name: string): Promise<ICloudProjectConnectorChange> {
		this._connectors = this._connectors.map(connector => connector.name === name ? { ...connector, connected: true } : connector);
		return { consentUrl: `https://example.com/consent/${encodeURIComponent(name)}` };
	}

	async disconnectConnector(name: string): Promise<void> {
		this._connectors = this._connectors.map(connector => connector.name === name ? { ...connector, connected: false } : connector);
	}

	//#endregion

	async listCopilotModels(): Promise<readonly ICloudProjectsModel[]> {
		return [{ modelId: 'model-default', name: 'Default model', reasoningEfforts: ['low', 'medium', 'high'], category: 'versatile' }, { modelId: 'model-fast', name: 'Fast model', reasoningEfforts: [], category: 'lightweight', preview: true }];
	}

	//#endregion

	private _update<T>(items: T[], match: (item: T) => boolean, patch: Partial<T>): void {
		const index = items.findIndex(match);
		if (index >= 0) {
			items[index] = { ...items[index], ...patch };
		}
	}
}
