/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { Codicon } from '../../../../../../base/common/codicons.js';
import { ThemeIcon } from '../../../../../../base/common/themables.js';
import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { ICloudProjectSessionSummary, parseCloudProjectSettings } from './cloudProjectsDataModels.js';
import { ICloudProjectsDataProvider, versionHeaders } from './cloudProjectsDataClient.js';
import { CloudProjectsMockDataClient, mockCoordinatorSessionId } from './cloudProjectsMockDataClient.js';
import { CloudProjectsCoordinatorActivityReader } from './cloudProjectsCoordinatorActivity.js';
import { cloudProjectsPaths } from './cloudProjectsPaths.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { parseCloudProjectsCommandReceipt } from './cloudProjectsChatApi.js';
import { parseCloudProjectsSharedProjectList } from './cloudProjectsShared.js';
import { CloudProjectsMockProvider, ICloudProject, ICloudProjectRepository, ICloudProjectsIndex, parseCloudProject, parseCloudProjectRepository, parseCloudProjectsIndex } from './cloudProjects.js';

/** How much a coordinator may do without asking, from the least (L1) to the most (L5) autonomous. */
export const enum CloudProjectAutonomy {
	L1 = 'L1',
	L2 = 'L2',
	L3 = 'L3',
	L4 = 'L4',
	L5 = 'L5',
}

/**
 * The body of a project creation. The service hashes the name, mode, repository identifiers in order and
 * the autonomy to recognize a retry, so the same body must be sent again byte for byte with the same command identifier.
 */
export interface ICloudProjectCreateRequest {
	readonly commandId: string;
	readonly name: string;
	readonly mode: string;
	/** May be empty. */
	readonly repositoryIds: readonly string[];
	readonly autonomy?: string;
}

/**
 * Builds the creation body in one place. The flat `mode` and `repositoryIds` shape is unconfirmed: one
 * client describes a `selection` wrapper instead, so this is the only place to change if that proves right.
 */
export function buildCloudProjectCreateRequest(input: { readonly commandId: string; readonly name: string; readonly repositoryIds: readonly string[]; readonly autonomy?: string }): ICloudProjectCreateRequest {
	return input.autonomy
		? { commandId: input.commandId, name: input.name, mode: 'selected', repositoryIds: input.repositoryIds, autonomy: input.autonomy }
		: { commandId: input.commandId, name: input.name, mode: 'selected', repositoryIds: input.repositoryIds };
}

export interface ICloudProjectAppearance {
	readonly icon?: string;
	readonly color?: string;
}

/** A worker session listed under a project. */
export interface ICloudProjectWorkerSession {
	readonly sessionId: string;
	readonly title: string;
	readonly status?: string;
}

/** The repositories of a project together with the version a conditional removal must present. */
export interface ICloudProjectRepositories {
	readonly repositories: readonly ICloudProjectRepository[];
	readonly etag: string | undefined;
}

/** One page of repository search results. */
export interface ICloudProjectRepositorySearchPage {
	readonly repositories: readonly ICloudProjectRepository[];
	/** The next page to ask for, if there is one. */
	readonly nextPage?: number;
	/** The search could not cover everything that matches. */
	readonly incomplete: boolean;
	/** Only the first part of the matches can be paged through. */
	readonly windowLimited: boolean;
}

/** The projects shared with the person. `truncated` says the list was cut short, so some may be missing. */
export interface ICloudProjectsSharedList {
	readonly projects: readonly ICloudProject[];
	readonly truncated: boolean;
}

export const CLOUD_PROJECT_REPOSITORY_SEARCH_MAX_BYTES = 256;
export const CLOUD_PROJECT_REPOSITORY_SEARCH_MAX_PAGE = 50;
/** How long creating a project may take; it can set up more than one thing before it answers. */
export const CLOUD_PROJECT_CREATE_TIMEOUT_MS = 45_000;

/**
 * The read and write operations the project tree needs. Reads only list data and never resume a sandbox.
 * Every write takes the command identifier its caller keeps across retries of one user command.
 */
export interface ICloudProjectsManagement {
	listProjects(): Promise<ICloudProjectsIndex>;
	listSharedProjects(): Promise<ICloudProjectsSharedList>;
	/** The workers of one project. `complete` is false when the list was cut short, so it can be shown as partial. */
	listWorkerSessions(projectId: string, coordinatorSessionId: string): Promise<{ readonly workers: readonly ICloudProjectWorkerSession[]; readonly complete: boolean }>;
	/** When each of these coordinators was last active, as far as the service says. Never fails. */
	getCoordinatorActivity(coordinatorSessionIds: readonly string[]): Promise<ReadonlyMap<string, string>>;
	getOpenInboxCount(projectId: string): Promise<number>;
	/** Reads one page, counted from 1, of the repositories the person can add. */
	searchRepositories(query: string, page?: number): Promise<readonly ICloudProjectRepository[]>;
	/** Reads one page of a repository search together with what is needed to page on and to say the result is partial. */
	searchRepositoryPage(query: string, page?: number): Promise<ICloudProjectRepositorySearchPage>;
	getProject(projectId: string): Promise<ICloudProject | undefined>;
	/** `authenticated`, `none` or `reauthorization_required`. */
	getGrantState(): Promise<string>;
	/** Sends the first message of a new project to its coordinator. */
	sendFirstMessage(coordinatorSessionId: string, commandId: string, text: string): Promise<void>;
	/** Makes the autonomy of the project the given level: reads the project's settings and writes only when they differ. Needs no repository and no coordinator. */
	ensureProjectAutonomy(projectId: string, autonomy: string, commandId: string): Promise<void>;
	/** Whether the service already accepted a command: `true` when it did, `false` when it never saw it, `undefined` when that can't be told. */
	wasCommandAccepted(commandId: string): Promise<boolean | 'rejected' | undefined>;
	createProject(request: ICloudProjectCreateRequest): Promise<ICloudProject | undefined>;
	renameProject(projectId: string, name: string, commandId: string): Promise<void>;
	setAppearance(projectId: string, appearance: ICloudProjectAppearance, commandId: string): Promise<void>;
	deleteProject(projectId: string, commandId: string): Promise<void>;
	listRepositories(projectId: string): Promise<ICloudProjectRepositories>;
	addRepositories(projectId: string, repositoryIds: readonly string[], commandId: string): Promise<void>;
	removeRepository(projectId: string, repositoryId: string, etag: string | undefined, commandId: string): Promise<void>;
}

const maxOwnRepositoryPages = 10;

const stopIncompleteCodes: ReadonlySet<string> = new Set(['project_coordinator_stop_incomplete', 'project_workers_stop_incomplete', 'project_automations_stop_incomplete']);

function asRecord(value: unknown): Record<string, unknown> | undefined {
	return typeof value === 'object' && value !== null && !Array.isArray(value) ? value as Record<string, unknown> : undefined;
}

function asString(value: unknown): string | undefined {
	return typeof value === 'string' ? value : undefined;
}

function pathSegment(value: string): string {
	return encodeURIComponent(value);
}

function invalidResponse(): CloudProjectsApiError {
	return new CloudProjectsApiError(localize('cloudProjects.invalidResponse', "The Cloud Projects service returned an invalid response."), 'invalid_response', undefined, false);
}

function parseRepositoryList(value: unknown): readonly ICloudProjectRepository[] | undefined {
	const record = asRecord(value);
	const list = Array.isArray(value) ? value
		: record && Array.isArray(record.repositories) ? record.repositories
			: asRecord(record?.repositories) && Array.isArray(asRecord(record?.repositories)?.repositories) ? asRecord(record?.repositories)?.repositories as unknown[]
				: undefined;
	return list?.map(parseCloudProjectRepository).filter((repository): repository is ICloudProjectRepository => !!repository);
}

/** The problem with a search text, or `undefined` when it can be sent. */
export function getCloudProjectRepositorySearchProblem(query: string): string | undefined {
	return new TextEncoder().encode(query).length > CLOUD_PROJECT_REPOSITORY_SEARCH_MAX_BYTES
		? localize('cloudProjects.repositories.search.tooLong', "The search text can be at most {0} bytes long.", CLOUD_PROJECT_REPOSITORY_SEARCH_MAX_BYTES)
		: undefined;
}

function parseSearchRepository(value: unknown): ICloudProjectRepository | undefined {
	const record = asRecord(value);
	const id = record?.id ?? record?.repositoryId;
	const repositoryId = typeof id === 'number' && Number.isSafeInteger(id) ? String(id) : asString(id);
	const fullName = asString(record?.fullName);
	return repositoryId && fullName ? { repositoryId, fullName } : undefined;
}

/**
 * Reads `{items, preferredItems?, exactMatch?, nextPage?, incomplete, windowLimited}`. An exact match and the
 * preferred items come first. The next page is only what the service names, never guessed from the item count.
 */
export function parseCloudProjectRepositorySearchPage(value: unknown): ICloudProjectRepositorySearchPage | undefined {
	const record = asRecord(value);
	if (!record || !Array.isArray(record.items)) {
		return undefined;
	}
	const ordered = [
		...(record.exactMatch ? [record.exactMatch] : []),
		...(Array.isArray(record.preferredItems) ? record.preferredItems : []),
		...record.items,
	];
	const seen = new Set<string>();
	const repositories: ICloudProjectRepository[] = [];
	for (const entry of ordered) {
		const repository = parseSearchRepository(entry);
		if (repository && !seen.has(repository.repositoryId)) {
			seen.add(repository.repositoryId);
			repositories.push(repository);
		}
	}
	const nextPage = typeof record.nextPage === 'number' && Number.isSafeInteger(record.nextPage) && record.nextPage >= 1 && record.nextPage <= CLOUD_PROJECT_REPOSITORY_SEARCH_MAX_PAGE ? record.nextPage : undefined;
	return { repositories, nextPage, incomplete: record.incomplete === true, windowLimited: record.windowLimited === true };
}

function toWorkerSessions(sessions: readonly ICloudProjectSessionSummary[]): readonly ICloudProjectWorkerSession[] {
	return sessions.map(session => ({ sessionId: session.sessionId, title: session.title ?? session.sessionId, status: session.status }));
}

/** Reads a project's open count from the inbox summary, which counts without paging through items. */
async function countOpenInboxEntries(data: ICloudProjectsDataProvider, projectId: string): Promise<number> {
	return (await data.getInboxSummary()).projects.find(project => project.projectId === projectId)?.open ?? 0;
}

/** Reads and writes projects over the Cloud Projects HTTP service. */
export class CloudProjectsManagementClient implements ICloudProjectsManagement {

	private readonly _coordinatorActivity: CloudProjectsCoordinatorActivityReader;

	constructor(private readonly api: CloudProjectsApiClient, private readonly data: ICloudProjectsDataProvider) {
		this._coordinatorActivity = new CloudProjectsCoordinatorActivityReader(api);
	}

	getCoordinatorActivity(coordinatorSessionIds: readonly string[]): Promise<ReadonlyMap<string, string>> {
		return this._coordinatorActivity.read(coordinatorSessionIds);
	}

	async listProjects(): Promise<ICloudProjectsIndex> {
		const index = parseCloudProjectsIndex(await this.api.get<unknown>('projects'));
		if (!index) {
			throw invalidResponse();
		}
		return index;
	}

	async listSharedProjects(): Promise<ICloudProjectsSharedList> {
		const body = await this.api.get<unknown>('multiplayer/projects');
		return { projects: parseCloudProjectsSharedProjectList(body).filter(project => !project.orchestrator), truncated: asRecord(body)?.truncated === true };
	}

	async listWorkerSessions(projectId: string, coordinatorSessionId: string): Promise<{ readonly workers: readonly ICloudProjectWorkerSession[]; readonly complete: boolean }> {
		const { workers, complete } = await this.data.listProjectWorkers({ projectId, coordinatorSessionId });
		return { workers: toWorkerSessions(workers), complete };
	}

	async getOpenInboxCount(projectId: string): Promise<number> {
		return countOpenInboxEntries(this.data, projectId);
	}

	async searchRepositories(query: string, page = 1): Promise<readonly ICloudProjectRepository[]> {
		return (await this.searchRepositoryPage(query, page)).repositories;
	}

	async searchRepositoryPage(query: string, page = 1): Promise<ICloudProjectRepositorySearchPage> {
		const tooLong = getCloudProjectRepositorySearchProblem(query);
		if (tooLong) {
			throw new CloudProjectsApiError(tooLong, 'invalid_repository_search', 400, false);
		}
		const pageNumber = Math.min(CLOUD_PROJECT_REPOSITORY_SEARCH_MAX_PAGE, Math.max(1, Math.floor(page)));
		let body: unknown;
		try {
			body = await this.api.get<unknown>(`repositories/search?q=${pathSegment(query)}&page=${pageNumber}`);
		} catch (error) {
			if (error instanceof CloudProjectsApiError && error.code === 'person_token_required') {
				return { repositories: await this._listOwnRepositories(query, pageNumber), incomplete: false, windowLimited: false };
			}
			throw error;
		}
		const result = parseCloudProjectRepositorySearchPage(body);
		if (!result) {
			throw invalidResponse();
		}
		return result;
	}

	/** The search route needs a token VS Code doesn't have, so the person's own repositories are listed and filtered here. */
	private async _listOwnRepositories(query: string, page: number): Promise<readonly ICloudProjectRepository[]> {
		if (page > 1) {
			return [];
		}
		const needle = query.trim().toLowerCase();
		const found: ICloudProjectRepository[] = [];
		let cursor: string | undefined;
		// An empty page can still have a next one, so only a missing cursor ends the list.
		for (let pages = 0; pages < maxOwnRepositoryPages; pages++) {
			const body = asRecord(await this.api.get<unknown>(`repositories?limit=100${cursor ? `&cursor=${pathSegment(cursor)}` : ''}`));
			const items = Array.isArray(body?.items) ? body.items : undefined;
			if (!items) {
				throw invalidResponse();
			}
			for (const item of items) {
				const record = asRecord(item);
				const repositoryId = typeof record?.id === 'number' ? String(record.id) : asString(record?.id);
				const fullName = asString(record?.fullName);
				if (repositoryId && fullName && fullName.toLowerCase().includes(needle)) {
					found.push({ repositoryId, fullName });
				}
			}
			cursor = asString(body?.nextCursor);
			if (!cursor) {
				break;
			}
		}
		return found;
	}

	async createProject(request: ICloudProjectCreateRequest): Promise<ICloudProject | undefined> {
		const body = await this.api.write<unknown>('projects', { ...request }, { timeoutMs: CLOUD_PROJECT_CREATE_TIMEOUT_MS });
		const record = asRecord(body);
		return parseCloudProject(record?.project ?? body);
	}

	async getProject(projectId: string): Promise<ICloudProject | undefined> {
		return (await this.listProjects()).projects.find(project => project.projectId === projectId);
	}

	async getGrantState(): Promise<string> {
		return (await this.data.getUserGrant()).state;
	}

	async sendFirstMessage(coordinatorSessionId: string, commandId: string, text: string): Promise<void> {
		const receipt = parseCloudProjectsCommandReceipt(commandId, await this.api.write<unknown>(cloudProjectsPaths.sessionCommands(coordinatorSessionId), { commandId, kind: 'send', payload: { text } }));
		if (receipt.status === 'rejected') {
			throw new CloudProjectsApiError(receipt.error ?? '', receipt.errorCode ?? 'rejected', 200, false);
		}
	}

	async ensureProjectAutonomy(projectId: string, autonomy: string, commandId: string): Promise<void> {
		const settings = parseCloudProjectSettings(await this.api.get<unknown>(cloudProjectsPaths.projectSettings(projectId)));
		if ((settings.effectiveAutonomy ?? settings.autonomy) !== autonomy) {
			await this.api.write(cloudProjectsPaths.projectSettings(projectId), { commandId, autonomy }, { method: 'PUT', headers: versionHeaders({ version: settings.version }) });
		}
	}

	async wasCommandAccepted(commandId: string): Promise<boolean | 'rejected' | undefined> {
		try {
			const status = asString(asRecord(await this.api.get<unknown>(`commands/${pathSegment(commandId)}`))?.status)?.toLowerCase();
			return status === undefined ? undefined : status === 'rejected' ? 'rejected' : true;
		} catch (error) {
			return error instanceof CloudProjectsApiError && error.status === 404 ? false : undefined;
		}
	}

	async renameProject(projectId: string, name: string, commandId: string): Promise<void> {
		await this.api.write(`projects/${pathSegment(projectId)}`, { commandId, name }, { method: 'PATCH' });
	}

	async setAppearance(projectId: string, appearance: ICloudProjectAppearance, commandId: string): Promise<void> {
		await this.api.write(`projects/${pathSegment(projectId)}/appearance`, { commandId, icon: appearance.icon, color: appearance.color }, { method: 'PUT' });
	}

	async deleteProject(projectId: string, commandId: string): Promise<void> {
		// Deleting sends no body and no precondition; stopping the project's parts can be incomplete, which is worth a couple more tries.
		for (let attempt = 0; ; attempt++) {
			try {
				await this.api.write(`projects/${pathSegment(projectId)}`, {}, { method: 'DELETE', omitBody: true, idField: 'none' });
				return;
			} catch (error) {
				if (error instanceof CloudProjectsApiError && error.outcomeUnknown && !stopIncompleteCodes.has(error.code)) {
					// No answer: the project is gone if it can no longer be read.
					if (!await this.getProject(projectId).catch(() => commandId)) {
						return;
					}
				}
				if (attempt >= 2 || !(error instanceof CloudProjectsApiError) || !stopIncompleteCodes.has(error.code)) {
					throw error;
				}
			}
		}
	}

	async listRepositories(projectId: string): Promise<ICloudProjectRepositories> {
		const { body, etag } = await this.api.getWithEtag<unknown>(`projects/${pathSegment(projectId)}/repositories`);
		const repositories = parseRepositoryList(body);
		if (!repositories) {
			throw invalidResponse();
		}
		return { repositories, etag: etag ?? asString(asRecord(body)?.etag) };
	}

	async addRepositories(projectId: string, repositoryIds: readonly string[], commandId: string): Promise<void> {
		await this.api.write(`projects/${pathSegment(projectId)}/repositories`, { commandId, repositoryIds });
	}

	async removeRepository(projectId: string, repositoryId: string, etag: string | undefined, commandId: string): Promise<void> {
		await this.api.write(
			`projects/${pathSegment(projectId)}/repositories/${pathSegment(repositoryId)}`,
			{ commandId },
			{ method: 'DELETE', headers: versionHeaders({ version: etag }) },
		);
	}
}

/** An in-memory implementation for development and tests that mirrors the service's observable behavior. */
export class CloudProjectsMockManagement implements ICloudProjectsManagement {

	private _projects: ICloudProject[] | undefined;
	private _version = 1;
	private readonly _created = Date.now();
	private readonly _handledCommands = new Set<string>();

	constructor(
		private readonly mock = new CloudProjectsMockProvider(),
		private readonly sharedProjects: readonly ICloudProject[] = [],
		private readonly data: ICloudProjectsDataProvider = new CloudProjectsMockDataClient(),
	) { }

	private async _getProjects(): Promise<ICloudProject[]> {
		return this._projects ??= [...await this.mock.listProjects()];
	}

	async listProjects(): Promise<ICloudProjectsIndex> {
		return { projects: [...await this._getProjects()], writable: true };
	}

	async listSharedProjects(): Promise<ICloudProjectsSharedList> {
		return { projects: this.sharedProjects, truncated: false };
	}

	async listWorkerSessions(projectId: string, coordinatorSessionId: string): Promise<{ readonly workers: readonly ICloudProjectWorkerSession[]; readonly complete: boolean }> {
		const { workers, complete } = await this.data.listProjectWorkers({ projectId, coordinatorSessionId });
		return { workers: toWorkerSessions(workers), complete };
	}

	async getCoordinatorActivity(coordinatorSessionIds: readonly string[]): Promise<ReadonlyMap<string, string>> {
		return new Map(coordinatorSessionIds.includes(mockCoordinatorSessionId) ? [[mockCoordinatorSessionId, new Date(this._created - 30 * 60_000).toISOString()]] : []);
	}

	async getOpenInboxCount(projectId: string): Promise<number> {
		return countOpenInboxEntries(this.data, projectId);
	}

	async searchRepositories(query: string, page = 1): Promise<readonly ICloudProjectRepository[]> {
		if (page > 1) {
			return [];
		}
		const all: readonly ICloudProjectRepository[] = [
			{ repositoryId: '1001', fullName: 'octo/aster-editor' },
			{ repositoryId: '1002', fullName: 'octo/aster-docs' },
			{ repositoryId: '1003', fullName: 'octo/aster-cli' },
		];
		const needle = query.trim().toLowerCase();
		return all.filter(repository => repository.fullName.toLowerCase().includes(needle));
	}

	async searchRepositoryPage(query: string, page = 1): Promise<ICloudProjectRepositorySearchPage> {
		return { repositories: await this.searchRepositories(query, page), incomplete: false, windowLimited: false };
	}

	async createProject(request: ICloudProjectCreateRequest): Promise<ICloudProject | undefined> {
		const projects = await this._getProjects();
		const repositories = (await this.searchRepositories('')).filter(repository => request.repositoryIds.includes(repository.repositoryId));
		const project: ICloudProject = {
			projectId: `mock-${request.commandId}`,
			name: request.name,
			createdAt: new Date(0).toISOString(),
			updatedAt: new Date(0).toISOString(),
			repositories: { mode: 'selected', repositories },
			coordinator: { sessionId: `mock-coordinator-${request.commandId}` },
		};
		if (!this._handledCommands.has(request.commandId)) {
			this._handledCommands.add(request.commandId);
			projects.push(project);
		}
		return project;
	}

	async getProject(projectId: string): Promise<ICloudProject | undefined> {
		return (await this._getProjects()).find(project => project.projectId === projectId);
	}

	async getGrantState(): Promise<string> {
		return 'authenticated';
	}

	async sendFirstMessage(_coordinatorSessionId: string, commandId: string, _text: string): Promise<void> {
		this.acceptedCommands.add(commandId);
	}

	readonly projectAutonomy = new Map<string, string>();
	readonly acceptedCommands = new Set<string>();

	async ensureProjectAutonomy(projectId: string, autonomy: string, _commandId?: string): Promise<void> {
		if (this.projectAutonomy.get(projectId) !== autonomy) {
			this.projectAutonomy.set(projectId, autonomy);
		}
	}

	async wasCommandAccepted(commandId: string): Promise<boolean | 'rejected' | undefined> {
		return this.acceptedCommands.has(commandId);
	}

	private async _update(projectId: string, commandId: string, update: (project: ICloudProject) => ICloudProject): Promise<void> {
		if (this._handledCommands.has(commandId)) {
			return;
		}
		this._handledCommands.add(commandId);
		const projects = await this._getProjects();
		const index = projects.findIndex(project => project.projectId === projectId);
		if (index < 0) {
			throw new CloudProjectsApiError(localize('cloudProjects.mockMissing', "The project does not exist."), 'not_found', 404, false);
		}
		projects[index] = update(projects[index]);
		this._version++;
	}

	renameProject(projectId: string, name: string, commandId: string): Promise<void> {
		return this._update(projectId, commandId, project => ({ ...project, name }));
	}

	setAppearance(projectId: string, appearance: ICloudProjectAppearance, commandId: string): Promise<void> {
		return this._update(projectId, commandId, project => ({ ...project, icon: appearance.icon, color: appearance.color }));
	}

	async deleteProject(projectId: string, commandId: string): Promise<void> {
		if (this._handledCommands.has(commandId)) {
			return;
		}
		this._handledCommands.add(commandId);
		this._projects = (await this._getProjects()).filter(project => project.projectId !== projectId);
	}

	async listRepositories(projectId: string): Promise<ICloudProjectRepositories> {
		const project = (await this._getProjects()).find(candidate => candidate.projectId === projectId);
		if (!project) {
			throw new CloudProjectsApiError(localize('cloudProjects.mockMissing', "The project does not exist."), 'not_found', 404, false);
		}
		return { repositories: project.repositories.repositories, etag: String(this._version) };
	}

	async addRepositories(projectId: string, repositoryIds: readonly string[], commandId: string): Promise<void> {
		const added = (await this.searchRepositories('')).filter(repository => repositoryIds.includes(repository.repositoryId));
		return this._update(projectId, commandId, project => ({
			...project,
			repositories: {
				...project.repositories,
				repositories: [...project.repositories.repositories, ...added.filter(repository => !project.repositories.repositories.some(existing => existing.repositoryId === repository.repositoryId))],
			},
		}));
	}

	async removeRepository(projectId: string, repositoryId: string, etag: string | undefined, commandId: string): Promise<void> {
		if (etag !== undefined && etag !== String(this._version)) {
			throw new CloudProjectsApiError(localize('cloudProjects.mockChanged', "The repositories changed."), 'precondition_failed', 412, false);
		}
		return this._update(projectId, commandId, project => ({
			...project,
			repositories: { ...project.repositories, repositories: project.repositories.repositories.filter(repository => repository.repositoryId !== repositoryId) },
		}));
	}
}

const iconNames: ReadonlyMap<string, ThemeIcon> = new Map([
	['Folder', Codicon.folder],
	['FolderGit', Codicon.repo],
	['FolderGit2', Codicon.repo],
	['GitBranch', Codicon.gitBranch],
	['GitPullRequest', Codicon.gitPullRequest],
	['GitMerge', Codicon.gitMerge],
	['Bug', Codicon.bug],
	['Rocket', Codicon.rocket],
	['Flask', Codicon.beaker],
	['FlaskConical', Codicon.beaker],
	['Globe', Codicon.globe],
	['Code', Codicon.code],
	['Code2', Codicon.code],
	['Terminal', Codicon.terminal],
	['Database', Codicon.database],
	['Server', Codicon.server],
	['Cloud', Codicon.cloud],
	['Package', Codicon.package],
	['Book', Codicon.book],
	['BookOpen', Codicon.book],
	['Shield', Codicon.shield],
	['ShieldCheck', Codicon.shield],
	['Zap', Codicon.zap],
	['Star', Codicon.star],
	['Heart', Codicon.heart],
	['Lightbulb', Codicon.lightbulb],
	['Settings', Codicon.settingsGear],
	['Wrench', Codicon.tools],
	['Hammer', Codicon.tools],
	['Bot', Codicon.robot],
	['Users', Codicon.organization],
	['Mail', Codicon.mail],
	['Bell', Codicon.bell],
	['Lock', Codicon.lock],
	['Key', Codicon.key],
	['Layers', Codicon.layers],
	['Box', Codicon.package],
	['Cpu', Codicon.chip],
]);

/** The icon shown for a project whose service-provided icon has no counterpart. */
export const cloudProjectFallbackIcon: ThemeIcon = Codicon.project;

/** Maps a Lucide icon name from the service to the nearest codicon; unknown names get {@link cloudProjectFallbackIcon}. */
export function cloudProjectIcon(name: string | undefined): ThemeIcon {
	return (name ? iconNames.get(name) : undefined) ?? cloudProjectFallbackIcon;
}

/** The icon names a user can choose from, in display order. */
export function getCloudProjectIconChoices(): readonly string[] {
	return [...iconNames.keys()];
}

/** Returns the color only when it is a plain hex color, because the service value is untrusted and ends up in styles. */
export function sanitizeCloudProjectColor(color: string | undefined): string | undefined {
	return color !== undefined && /^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/iu.test(color) ? color : undefined;
}

export const enum CloudProjectErrorKind {
	SignedOut = 'signedOut',
	NotAuthorized = 'notAuthorized',
	NotFound = 'notFound',
	PreconditionFailed = 'preconditionFailed',
	OutcomeUnknown = 'outcomeUnknown',
	Other = 'other',
}

/** Classifies a failure so each state is presented, and recovered from, the right way. */
export function classifyCloudProjectsError(error: unknown): CloudProjectErrorKind {
	if (error instanceof CloudProjectsApiError) {
		if (error.code === 'not_signed_in') {
			return CloudProjectErrorKind.SignedOut;
		}
		if (error.code === 'not_authorized' || error.status === 401 || error.status === 403) {
			return CloudProjectErrorKind.NotAuthorized;
		}
		if (error.status === 404 || error.status === 410) {
			return CloudProjectErrorKind.NotFound;
		}
		if (error.status === 412 || error.code === 'precondition_failed') {
			return CloudProjectErrorKind.PreconditionFailed;
		}
		if (error.outcomeUnknown) {
			return CloudProjectErrorKind.OutcomeUnknown;
		}
	}
	return CloudProjectErrorKind.Other;
}

/** Whether removing the repository would leave the project without any, which the service does not allow. */
export function canRemoveCloudProjectRepository(project: ICloudProject): boolean {
	return project.repositories.repositories.length > 1;
}
