/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { createCloudProjectsCommandId } from './cloudProjects.js';
import {
	ICloudProjectsDataProvider,
	ICloudProjectsInboxSettleResult,
	ICloudProjectsStopOptions,
	ICloudProjectsWriteRequestOptions,
} from './cloudProjectsDataClient.js';
import {
	filterCoordinatorWorkers,
	ICloudProjectCommandResult,
	ICloudProjectInboxEntry,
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

/** A deterministic, stateful in-memory implementation of the data surface for developing and testing views. */
export class CloudProjectsMockDataClient implements ICloudProjectsDataProvider {
	private readonly _sessions = createMockSessions();
	private readonly _inbox = createMockInbox();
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
