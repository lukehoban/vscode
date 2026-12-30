/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { Codicon } from '../../../../../../base/common/codicons.js';
import { ThemeIcon } from '../../../../../../base/common/themables.js';
import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { ICloudProjectSessionSummary } from './cloudProjectsDataModels.js';
import { ICloudProjectsDataProvider } from './cloudProjectsDataClient.js';
import { CloudProjectsMockDataClient } from './cloudProjectsMockDataClient.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { CloudProjectsMockProvider, filterVisibleCloudProjects, ICloudProject, ICloudProjectRepository, ICloudProjectsIndex, parseCloudProject, parseCloudProjectRepository, parseCloudProjectsIndex } from './cloudProjects.js';

/** How much a coordinator may do without asking. The service decides which values it accepts. */
export const enum CloudProjectAutonomy {
	Review = 'review',
	Balanced = 'balanced',
	Autonomous = 'autonomous',
}

export interface ICloudProjectCreateRequest {
	readonly commandId: string;
	readonly name: string;
	readonly repositoryIds: readonly string[];
	readonly autonomy: CloudProjectAutonomy;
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

/**
 * The read and write operations the project tree needs. Reads only list data and never resume a sandbox.
 * Every write takes the command identifier its caller keeps across retries of one user command.
 */
export interface ICloudProjectsManagement {
	listProjects(): Promise<ICloudProjectsIndex>;
	listSharedProjects(): Promise<readonly ICloudProject[]>;
	listWorkerSessions(coordinatorSessionId: string): Promise<readonly ICloudProjectWorkerSession[]>;
	getOpenInboxCount(projectId: string): Promise<number>;
	searchRepositories(query: string): Promise<readonly ICloudProjectRepository[]>;
	createProject(request: ICloudProjectCreateRequest): Promise<ICloudProject | undefined>;
	renameProject(projectId: string, name: string, commandId: string): Promise<void>;
	setAppearance(projectId: string, appearance: ICloudProjectAppearance, commandId: string): Promise<void>;
	deleteProject(projectId: string, commandId: string): Promise<void>;
	listRepositories(projectId: string): Promise<ICloudProjectRepositories>;
	addRepositories(projectId: string, repositoryIds: readonly string[], commandId: string): Promise<void>;
	removeRepository(projectId: string, repositoryId: string, etag: string | undefined, commandId: string): Promise<void>;
}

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

function parseProjectList(value: unknown): readonly ICloudProject[] | undefined {
	const record = asRecord(value);
	const list = Array.isArray(value) ? value : record && Array.isArray(record.projects) ? record.projects : undefined;
	return list ? filterVisibleCloudProjects(list.map(parseCloudProject).filter((project): project is ICloudProject => !!project)) : undefined;
}

function parseRepositoryList(value: unknown): readonly ICloudProjectRepository[] | undefined {
	const record = asRecord(value);
	const list = Array.isArray(value) ? value
		: record && Array.isArray(record.repositories) ? record.repositories
			: asRecord(record?.repositories) && Array.isArray(asRecord(record?.repositories)?.repositories) ? asRecord(record?.repositories)?.repositories as unknown[]
				: undefined;
	return list?.map(parseCloudProjectRepository).filter((repository): repository is ICloudProjectRepository => !!repository);
}

function toWorkerSessions(sessions: readonly ICloudProjectSessionSummary[]): readonly ICloudProjectWorkerSession[] {
	return sessions.map(session => ({ sessionId: session.sessionId, title: session.title ?? session.sessionId, status: session.status }));
}

/** Counts the open entries across every page of a project's inbox. */
async function countOpenInboxEntries(data: ICloudProjectsDataProvider, projectId: string): Promise<number> {
	let count = 0;
	let cursor: string | undefined;
	const seen = new Set<string>();
	for (let pages = 0; pages < 20; pages++) {
		const page = await data.listInboxEntries(projectId, 'open', { cursor });
		count += page.items.length;
		if (!page.nextCursor || seen.has(page.nextCursor)) {
			break;
		}
		seen.add(page.nextCursor);
		cursor = page.nextCursor;
	}
	return count;
}

/** Reads and writes projects over the Cloud Projects HTTP service. */
export class CloudProjectsManagementClient implements ICloudProjectsManagement {

	constructor(private readonly api: CloudProjectsApiClient, private readonly data: ICloudProjectsDataProvider) { }

	async listProjects(): Promise<ICloudProjectsIndex> {
		const index = parseCloudProjectsIndex(await this.api.get<unknown>('projects'));
		if (!index) {
			throw invalidResponse();
		}
		return index;
	}

	async listSharedProjects(): Promise<readonly ICloudProject[]> {
		const projects = parseProjectList(await this.api.get<unknown>('multiplayer/projects'));
		if (!projects) {
			throw invalidResponse();
		}
		return projects;
	}

	async listWorkerSessions(coordinatorSessionId: string): Promise<readonly ICloudProjectWorkerSession[]> {
		return toWorkerSessions(await this.data.listCoordinatorWorkers(coordinatorSessionId));
	}

	async getOpenInboxCount(projectId: string): Promise<number> {
		return countOpenInboxEntries(this.data, projectId);
	}

	async searchRepositories(query: string): Promise<readonly ICloudProjectRepository[]> {
		const repositories = parseRepositoryList(await this.api.get<unknown>(`repositories/search?q=${pathSegment(query)}`));
		if (!repositories) {
			throw invalidResponse();
		}
		return repositories;
	}

	async createProject(request: ICloudProjectCreateRequest): Promise<ICloudProject | undefined> {
		const body = await this.api.write<unknown>('projects', {
			commandId: request.commandId,
			name: request.name,
			selection: { mode: 'selected', repositoryIds: request.repositoryIds },
			autonomy: request.autonomy,
		});
		const record = asRecord(body);
		return parseCloudProject(record?.project ?? body);
	}

	async renameProject(projectId: string, name: string, commandId: string): Promise<void> {
		await this.api.write(`projects/${pathSegment(projectId)}`, { commandId, name }, { method: 'PATCH' });
	}

	async setAppearance(projectId: string, appearance: ICloudProjectAppearance, commandId: string): Promise<void> {
		await this.api.write(`projects/${pathSegment(projectId)}/appearance`, { commandId, icon: appearance.icon, color: appearance.color }, { method: 'PUT' });
	}

	async deleteProject(projectId: string, commandId: string): Promise<void> {
		await this.api.write(`projects/${pathSegment(projectId)}`, { commandId }, { method: 'DELETE' });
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
			{ method: 'DELETE', headers: etag ? { 'If-Match': etag } : undefined },
		);
	}
}

/** An in-memory implementation for development and tests that mirrors the service's observable behavior. */
export class CloudProjectsMockManagement implements ICloudProjectsManagement {

	private _projects: ICloudProject[] | undefined;
	private _version = 1;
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

	async listSharedProjects(): Promise<readonly ICloudProject[]> {
		return this.sharedProjects;
	}

	async listWorkerSessions(coordinatorSessionId: string): Promise<readonly ICloudProjectWorkerSession[]> {
		return toWorkerSessions(await this.data.listCoordinatorWorkers(coordinatorSessionId));
	}

	async getOpenInboxCount(projectId: string): Promise<number> {
		return countOpenInboxEntries(this.data, projectId);
	}

	async searchRepositories(query: string): Promise<readonly ICloudProjectRepository[]> {
		const all: readonly ICloudProjectRepository[] = [
			{ repositoryId: '1001', fullName: 'octo/aster-editor' },
			{ repositoryId: '1002', fullName: 'octo/aster-docs' },
			{ repositoryId: '1003', fullName: 'octo/aster-cli' },
		];
		const needle = query.trim().toLowerCase();
		return all.filter(repository => repository.fullName.toLowerCase().includes(needle));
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
			coordinator: null,
		};
		if (!this._handledCommands.has(request.commandId)) {
			this._handledCommands.add(request.commandId);
			projects.push(project);
		}
		return project;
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
