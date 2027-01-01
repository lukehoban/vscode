/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { decodeBase64, encodeHex, VSBuffer } from '../../../../../../base/common/buffer.js';
import { generateUuid } from '../../../../../../base/common/uuid.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';

export interface ICloudProjectRepository {
	readonly repositoryId: string;
	readonly fullName: string;
}

export interface ICloudProject {
	readonly projectId: string;
	readonly name: string;
	readonly createdAt: string;
	readonly updatedAt: string;
	readonly color?: string;
	readonly icon?: string;
	readonly orchestrator?: boolean;
	/** A link the service gave for opening the project on the web; only ever an https link. */
	readonly link?: string;
	/** The service-reported lifecycle state, such as `stopped`. Unknown values are preserved but not interpreted. */
	readonly status?: string;
	readonly repositories: {
		readonly mode: string;
		readonly repositories: readonly ICloudProjectRepository[];
		readonly truncated?: boolean;
	};
	readonly coordinator?: {
		readonly sessionId?: string;
		readonly hold?: { readonly resetAt?: string };
		/** When the coordinator's session was last active. Read apart from the project, which does not say it. */
		readonly lastActivityAt?: string;
	} | null;
}

export interface ICloudProjectsIndex {
	readonly projects: readonly ICloudProject[];
	readonly writable: boolean;
}

export interface ICloudProjectToolCall {
	readonly id: string;
	readonly name: string;
	readonly status: string;
	readonly input?: string;
	readonly output?: string;
	readonly error?: string;
	readonly progressMessage?: string;
}

export interface ICloudProjectMessage {
	readonly id: string;
	readonly role: string;
	readonly text: string;
	readonly turnId?: string;
	readonly source?: string;
	readonly createdAt?: string;
	readonly streaming?: boolean;
	readonly quiet?: boolean;
	readonly automationRunId?: string;
	readonly tools: readonly ICloudProjectToolCall[];
	readonly parts: readonly { readonly kind: string; readonly text?: string; readonly toolId?: string }[];
	readonly images: readonly { readonly contentType?: string; readonly data?: string; readonly expired?: boolean }[];
	readonly content?: { readonly cursor: string; readonly bytes: number; readonly digest: string };
}

export interface ICloudProjectSession {
	readonly sessionId: string;
	readonly projectId?: string;
	readonly title?: string;
	readonly status?: string;
	readonly activeTurnId?: string;
	readonly error?: string;
	/** Set for a worker's session; a coordinator's has none. */
	readonly parentSessionId?: string;
	readonly messages: readonly ICloudProjectMessage[];
}

export interface ICloudProjectWorker {
	readonly workerId: string;
	readonly name: string;
	readonly state: string;
	readonly sessionId?: string;
	readonly updatedAt?: string;
}

export interface ICloudProjectActivity {
	readonly activityId: string;
	readonly text: string;
	readonly createdAt?: string;
}

export interface ICloudProjectOutput {
	readonly outputId: string;
	readonly title: string;
	readonly url?: string;
	readonly createdAt?: string;
}

export interface ICloudProjectInboxItem {
	readonly itemId: string;
	readonly projectId?: string;
	readonly sessionId?: string;
	readonly title: string;
	readonly state: string;
	readonly createdAt?: string;
}

export interface ICloudProjectAutomation {
	readonly automationId: string;
	readonly name: string;
	readonly enabled: boolean;
	readonly schedule?: string;
}

export interface ICloudProjectsProvider {
	getProjectIndex(): Promise<ICloudProjectsIndex>;
	listProjects(): Promise<readonly ICloudProject[]>;
	getProject(projectId: string): Promise<ICloudProject | undefined>;
	listWorkers(projectId: string): Promise<readonly ICloudProjectWorker[]>;
	listActivity(projectId: string): Promise<readonly ICloudProjectActivity[]>;
	listOutputs(projectId: string): Promise<readonly ICloudProjectOutput[]>;
	listSessions(view: 'active' | 'archived'): Promise<readonly ICloudProjectSession[]>;
	getSession(sessionId: string): Promise<ICloudProjectSession | undefined>;
	listInbox(projectId?: string, state?: 'open' | 'resolved' | 'snoozed'): Promise<readonly ICloudProjectInboxItem[]>;
	listAutomations(projectId: string): Promise<readonly ICloudProjectAutomation[]>;
}

export function asRecord(value: unknown): Record<string, unknown> | undefined {
	return typeof value === 'object' && value !== null && !Array.isArray(value) ? value as Record<string, unknown> : undefined;
}

export function asString(value: unknown): string | undefined {
	return typeof value === 'string' ? value : undefined;
}

export function asRepositoryId(value: unknown): string | undefined {
	if (typeof value === 'number' && Number.isFinite(value)) {
		return String(value);
	}
	return asString(value);
}

export function parseCloudProjectRepository(value: unknown): ICloudProjectRepository | undefined {
	const record = asRecord(value);
	const repositoryId = asRepositoryId(record?.repositoryId);
	const fullName = asString(record?.fullName);
	return repositoryId && fullName ? { repositoryId, fullName } : undefined;
}

export function parseCloudProject(value: unknown): ICloudProject | undefined {
	const record = asRecord(value);
	const projectId = asString(record?.projectId);
	const name = asString(record?.name);
	const createdAt = asString(record?.createdAt);
	const updatedAt = asString(record?.updatedAt);
	if (!record || !projectId || !name || !createdAt || !updatedAt) {
		return undefined;
	}

	const repositoryData = asRecord(record.repositories);
	const repositories = Array.isArray(repositoryData?.repositories)
		? repositoryData.repositories.map(parseCloudProjectRepository).filter((repository): repository is ICloudProjectRepository => !!repository)
		: [];
	const coordinatorData = record.coordinator === null ? null : asRecord(record.coordinator);
	const holdData = asRecord(coordinatorData?.hold);
	const coordinator = coordinatorData === null ? null : coordinatorData ? {
		sessionId: asString(coordinatorData.sessionId),
		hold: holdData ? { resetAt: asString(holdData.resetAt) } : undefined,
	} : undefined;

	return {
		projectId,
		name,
		createdAt,
		updatedAt,
		color: asString(record.color),
		icon: asString(record.icon),
		orchestrator: typeof record.orchestrator === 'boolean' ? record.orchestrator : undefined,
		status: asString(record.status),
		repositories: {
			mode: asString(repositoryData?.mode) ?? 'selected',
			repositories,
			truncated: typeof repositoryData?.truncated === 'boolean' ? repositoryData.truncated : undefined,
		},
		coordinator,
	};
}

export function parseCloudProjectsIndex(value: unknown): ICloudProjectsIndex | undefined {
	const record = asRecord(value);
	if (!record || !Array.isArray(record.projects) || typeof record.writable !== 'boolean') {
		return undefined;
	}
	return {
		projects: filterVisibleCloudProjects(record.projects.map(parseCloudProject).filter((project): project is ICloudProject => !!project)),
		writable: record.writable,
	};
}

/** Generates the UUID callers must retain across retries of one user command. */
export function createCloudProjectsCommandId(): string {
	return generateUuid();
}

/** Generates the UUID callers must retain across retries of one automation run request. */
export function createCloudProjectsRequestId(): string {
	return generateUuid();
}

function parseToolCall(value: unknown): ICloudProjectToolCall | undefined {
	const record = asRecord(value);
	const id = asString(record?.id);
	const name = asString(record?.name);
	const status = asString(record?.status);
	return record && id && name && status ? {
		id,
		name,
		status,
		input: asString(record.input),
		output: asString(record.output),
		error: asString(record.error),
		progressMessage: asString(record.progressMessage),
	} : undefined;
}

export function parseCloudProjectMessage(value: unknown): ICloudProjectMessage | undefined {
	const record = asRecord(value);
	const id = asString(record?.id);
	const role = asString(record?.role);
	const text = asString(record?.text);
	if (!record || !id || !role || text === undefined) {
		return undefined;
	}

	const content = asRecord(record.content);
	const contentCursor = asString(content?.cursor);
	return {
		id,
		role,
		text,
		turnId: asString(record.turnId),
		source: asString(record.source),
		createdAt: asString(record.createdAt),
		streaming: typeof record.streaming === 'boolean' ? record.streaming : undefined,
		quiet: typeof record.quiet === 'boolean' ? record.quiet : undefined,
		...(asString(record.automationRunId) ? { automationRunId: asString(record.automationRunId) } : {}),
		tools: Array.isArray(record.tools) ? record.tools.map(parseToolCall).filter((tool): tool is ICloudProjectToolCall => !!tool) : [],
		parts: Array.isArray(record.parts) ? record.parts.flatMap(part => {
			const partRecord = asRecord(part);
			const kind = asString(partRecord?.kind);
			return kind ? [{ kind, text: asString(partRecord?.text), toolId: asString(partRecord?.toolId) }] : [];
		}) : [],
		images: Array.isArray(record.images) ? record.images.flatMap(image => {
			const imageRecord = asRecord(image);
			return imageRecord ? [{
				contentType: asString(imageRecord.contentType),
				data: asString(imageRecord.data),
				expired: typeof imageRecord.expired === 'boolean' ? imageRecord.expired : undefined,
			}] : [];
		}) : [],
		content: content && contentCursor && typeof content.bytes === 'number' && Number.isSafeInteger(content.bytes) && content.bytes >= 0 && typeof content.digest === 'string'
			? { cursor: contentCursor, bytes: content.bytes, digest: content.digest }
			: undefined,
	};
}

export function parseCloudProjectSession(value: unknown): ICloudProjectSession | undefined {
	const record = asRecord(value);
	if (!record) {
		return undefined;
	}
	const sessionRecord = asRecord(record?.session) ?? record;
	const sessionId = asString(sessionRecord.sessionId) ?? asString(sessionRecord.id);
	if (!sessionId) {
		return undefined;
	}
	const messages = Array.isArray(record.messages)
		? record.messages.map(parseCloudProjectMessage).filter((message): message is ICloudProjectMessage => !!message)
		: [];
	return {
		sessionId,
		projectId: asString(sessionRecord.projectId),
		title: asString(sessionRecord.title),
		status: asString(sessionRecord.status),
		activeTurnId: asString(sessionRecord.activeTurnId),
		error: asString(sessionRecord.error),
		parentSessionId: asString(asRecord(sessionRecord.navigation)?.parentSessionId) ?? asString(sessionRecord.parentSessionId)
			// The response may nest the record under `session` and put the parent beside it.
			?? asString(asRecord(record?.navigation)?.parentSessionId) ?? asString(record?.parentSessionId),
		messages,
	};
}

export interface ICloudProjectsHistorySlice {
	readonly cursor: string;
	readonly data: string;
	readonly nextCursor?: string;
}

const maxHistorySlices = 512;
const maxHistoryBytes = 8 * 1024 * 1024;

/** Rebuilds a shortened message only after every history slice matches its declared byte count and digest. */
export async function restoreShortenedCloudProjectMessage(
	content: NonNullable<ICloudProjectMessage['content']>,
	readSlice: (cursor: string) => Promise<ICloudProjectsHistorySlice>,
): Promise<ICloudProjectMessage | undefined> {
	const slices: VSBuffer[] = [];
	const seenCursors = new Set<string>();
	let cursor: string | undefined = content.cursor;
	let total = 0;
	if (content.bytes > maxHistoryBytes) {
		throw new Error('Cloud Projects history content is too large.');
	}
	while (cursor) {
		if (seenCursors.size >= maxHistorySlices) {
			throw new Error('Cloud Projects history content has too many slices.');
		}
		if (seenCursors.has(cursor)) {
			throw new Error('Cloud Projects history contains a repeated cursor.');
		}
		seenCursors.add(cursor);
		const slice = await readSlice(cursor);
		if (slice.cursor !== cursor) {
			throw new Error('Cloud Projects history returned an unexpected cursor.');
		}
		const decoded = decodeBase64(slice.data);
		total += decoded.byteLength;
		if (total > maxHistoryBytes) {
			throw new Error('Cloud Projects history content is too large.');
		}
		slices.push(decoded);
		cursor = slice.nextCursor;
	}

	const bytes = VSBuffer.concat(slices);
	if (bytes.byteLength !== content.bytes) {
		throw new Error('Cloud Projects history content length did not match.');
	}
	const digestInput = new Uint8Array(bytes.byteLength);
	digestInput.set(bytes.buffer);
	const digest = encodeHex(VSBuffer.wrap(new Uint8Array(await crypto.subtle.digest('SHA-256', digestInput))));
	const expectedDigest = content.digest.replace(/^sha256:/i, '').toLowerCase();
	if (digest !== expectedDigest) {
		throw new Error('Cloud Projects history content digest did not match.');
	}

	const parsed: unknown = JSON.parse(bytes.toString());
	return parseCloudProjectMessage(parsed);
}

const mockProject: ICloudProject = {
	projectId: 'project-aster',
	name: 'Aster editor',
	createdAt: '2025-01-14T09:00:00Z',
	updatedAt: '2025-01-18T16:30:00Z',
	color: 'violet',
	icon: 'CodeXml',
	repositories: {
		mode: 'selected',
		repositories: [
			{ repositoryId: '981234', fullName: 'octo/aster-editor' },
			{ repositoryId: '981235', fullName: 'octo/aster-docs' },
		],
	},
	coordinator: { sessionId: 'session-coordinator' },
};

const mockOrchestratorProject: ICloudProject = {
	projectId: 'project-internal-orchestrator',
	name: 'Internal coordination project',
	createdAt: '2025-01-14T09:00:00Z',
	updatedAt: '2025-01-18T16:30:00Z',
	orchestrator: true,
	repositories: { mode: 'selected', repositories: [] },
};

function createSampleProject(id: string, name: string, icon?: string, color?: string): ICloudProject {
	return {
		projectId: `project-${id}`,
		name,
		createdAt: '2025-01-10T09:00:00Z',
		updatedAt: '2025-01-15T12:00:00Z',
		icon,
		color,
		repositories: { mode: 'selected', repositories: [{ repositoryId: '981236', fullName: `octo/${id}` }] },
		coordinator: { sessionId: `session-${id}` },
	};
}

/** More sample projects, which show different icons and colors. The last one has neither. */
export const cloudProjectsAppearanceSamples: readonly ICloudProject[] = [
	createSampleProject('docs', 'Docs site', 'BookOpen', 'green'),
	createSampleProject('design', 'Design refresh', 'Palette', 'pink'),
	createSampleProject('release', 'Release train', 'Rocket', 'orange'),
	createSampleProject('garden', 'Garden planner', 'Sprout', 'yellow'),
	createSampleProject('flaky', 'Flaky tests', 'Bug', 'red'),
	createSampleProject('pipeline', 'Data pipeline', 'Database', 'neutral'),
	createSampleProject('weather', 'Weather station', 'CloudSun', 'blue'),
	createSampleProject('idea', 'New idea'),
];

const mockSession: ICloudProjectSession = {
	sessionId: 'session-coordinator',
	projectId: mockProject.projectId,
	title: 'Improve keyboard navigation',
	status: 'waiting',
	messages: [
		{
			id: 'message-user',
			role: 'user',
			text: 'Please review keyboard navigation in the editor.',
			createdAt: '2025-01-18T16:20:00Z',
			tools: [],
			parts: [{ kind: 'text', text: 'Please review keyboard navigation in the editor.' }],
			images: [],
		},
		{
			id: 'message-coordinator',
			role: 'assistant',
			text: 'I delegated a focused review and am waiting for the result.',
			createdAt: '2025-01-18T16:21:00Z',
			tools: [{
				id: 'tool-review',
				name: 'delegate_review',
				status: 'completed',
				input: '{"scope":"keyboard navigation"}',
				output: 'Review worker started.',
			}],
			parts: [{ kind: 'tool', toolId: 'tool-review' }],
			images: [],
		},
	],
};

const mockWorkers: readonly ICloudProjectWorker[] = [
	{ workerId: 'worker-review', name: 'Keyboard review', state: 'running', sessionId: 'session-review', updatedAt: '2025-01-18T16:22:00Z' },
	{ workerId: 'worker-tests', name: 'Run focused tests', state: 'completed', sessionId: 'session-tests', updatedAt: '2025-01-18T16:24:00Z' },
];

const mockActivity: readonly ICloudProjectActivity[] = [
	{ activityId: 'activity-1', text: 'A review worker started.', createdAt: '2025-01-18T16:22:00Z' },
	{ activityId: 'activity-2', text: 'The test worker completed its run.', createdAt: '2025-01-18T16:24:00Z' },
];

const mockOutputs: readonly ICloudProjectOutput[] = [
	{ outputId: 'output-review', title: 'Keyboard navigation review', url: 'https://github.com/octo/aster-editor/pull/42', createdAt: '2025-01-18T16:25:00Z' },
];

const mockInbox: readonly ICloudProjectInboxItem[] = [
	{ itemId: 'inbox-approval', projectId: mockProject.projectId, sessionId: mockSession.sessionId, title: 'Review the proposed changes', state: 'open', createdAt: '2025-01-18T16:26:00Z' },
];

const mockAutomations: readonly ICloudProjectAutomation[] = [
	{ automationId: 'automation-weekly', name: 'Weekly dependency review', enabled: true, schedule: '0 9 * * 1' },
];

function isServiceUnavailable(error: unknown): boolean {
	return error instanceof TypeError
		|| error instanceof CloudProjectsApiError && (
			error.code === 'gateway_miss'
			|| error.status === 408
			|| error.status !== undefined && error.status >= 500
		);
}

class CloudProjectsFallbackProvider implements ICloudProjectsProvider {
	constructor(
		private readonly serviceProvider: ICloudProjectsProvider,
		private readonly mockProvider: ICloudProjectsProvider,
	) { }

	private async _read<T>(serviceRead: () => Promise<T>, mockRead: () => Promise<T>): Promise<T> {
		try {
			return await serviceRead();
		} catch (error) {
			if (isServiceUnavailable(error)) {
				return mockRead();
			}
			throw error;
		}
	}

	getProjectIndex(): Promise<ICloudProjectsIndex> {
		return this._read(() => this.serviceProvider.getProjectIndex(), () => this.mockProvider.getProjectIndex());
	}

	listProjects(): Promise<readonly ICloudProject[]> {
		return this._read(() => this.serviceProvider.listProjects(), () => this.mockProvider.listProjects());
	}

	getProject(projectId: string): Promise<ICloudProject | undefined> {
		return this._read(() => this.serviceProvider.getProject(projectId), () => this.mockProvider.getProject(projectId));
	}

	listWorkers(projectId: string): Promise<readonly ICloudProjectWorker[]> {
		return this._read(() => this.serviceProvider.listWorkers(projectId), () => this.mockProvider.listWorkers(projectId));
	}

	listActivity(projectId: string): Promise<readonly ICloudProjectActivity[]> {
		return this._read(() => this.serviceProvider.listActivity(projectId), () => this.mockProvider.listActivity(projectId));
	}

	listOutputs(projectId: string): Promise<readonly ICloudProjectOutput[]> {
		return this._read(() => this.serviceProvider.listOutputs(projectId), () => this.mockProvider.listOutputs(projectId));
	}

	listSessions(view: 'active' | 'archived'): Promise<readonly ICloudProjectSession[]> {
		return this._read(() => this.serviceProvider.listSessions(view), () => this.mockProvider.listSessions(view));
	}

	getSession(sessionId: string): Promise<ICloudProjectSession | undefined> {
		return this._read(() => this.serviceProvider.getSession(sessionId), () => this.mockProvider.getSession(sessionId));
	}

	listInbox(projectId?: string, state?: 'open' | 'resolved' | 'snoozed'): Promise<readonly ICloudProjectInboxItem[]> {
		return this._read(() => this.serviceProvider.listInbox(projectId, state), () => this.mockProvider.listInbox(projectId, state));
	}

	listAutomations(projectId: string): Promise<readonly ICloudProjectAutomation[]> {
		return this._read(() => this.serviceProvider.listAutomations(projectId), () => this.mockProvider.listAutomations(projectId));
	}
}

/** A deterministic provider for developing and testing project views without a service connection. */
export class CloudProjectsMockProvider implements ICloudProjectsProvider {
	constructor(private readonly moreProjects: readonly ICloudProject[] = []) { }

	async getProjectIndex(): Promise<ICloudProjectsIndex> {
		return { projects: await this.listProjects(), writable: true };
	}

	async listProjects(): Promise<readonly ICloudProject[]> {
		return filterVisibleCloudProjects([mockProject, mockOrchestratorProject, ...this.moreProjects]);
	}

	async getProject(projectId: string): Promise<ICloudProject | undefined> {
		return (await this.listProjects()).find(project => project.projectId === projectId);
	}

	async listWorkers(projectId: string): Promise<readonly ICloudProjectWorker[]> {
		return projectId === mockProject.projectId ? mockWorkers : [];
	}

	async listActivity(projectId: string): Promise<readonly ICloudProjectActivity[]> {
		return projectId === mockProject.projectId ? mockActivity : [];
	}

	async listOutputs(projectId: string): Promise<readonly ICloudProjectOutput[]> {
		return projectId === mockProject.projectId ? mockOutputs : [];
	}

	async listSessions(view: 'active' | 'archived'): Promise<readonly ICloudProjectSession[]> {
		return view === 'active' ? [mockSession] : [];
	}

	async getSession(sessionId: string): Promise<ICloudProjectSession | undefined> {
		return sessionId === mockSession.sessionId ? mockSession : undefined;
	}

	async listInbox(projectId?: string, state?: 'open' | 'resolved' | 'snoozed'): Promise<readonly ICloudProjectInboxItem[]> {
		return mockInbox.filter(item => (!projectId || item.projectId === projectId) && (!state || item.state === state));
	}

	async listAutomations(projectId: string): Promise<readonly ICloudProjectAutomation[]> {
		return projectId === mockProject.projectId ? mockAutomations : [];
	}
}

export function filterVisibleCloudProjects(projects: readonly ICloudProject[]): readonly ICloudProject[] {
	return projects.filter(project => project.orchestrator !== true);
}

/** Returns no provider while disabled, preventing the feature from making requests or contributing UI. */
export function selectCloudProjectsProvider<T extends ICloudProjectsProvider>(
	enabled: boolean,
	useMockProvider: boolean,
	serviceProvider: T,
	mockProvider: ICloudProjectsProvider,
): ICloudProjectsProvider | undefined {
	if (!enabled) {
		return undefined;
	}
	return useMockProvider ? mockProvider : new CloudProjectsFallbackProvider(serviceProvider, mockProvider);
}
