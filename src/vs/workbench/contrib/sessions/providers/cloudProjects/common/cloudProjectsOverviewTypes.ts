/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { asRecord, asRepositoryId, asString } from './cloudProjects.js';
import { ICloudProjectsPage, parseCloudProjectsList, parseCloudProjectsPage, sanitizeCloudProjectsText, sanitizeGitHubUrl } from './cloudProjectsDataModels.js';

/** The largest artifact that is downloaded. The service allows up to this size. */
export const CLOUD_PROJECTS_MAX_ARTIFACT_BYTES = 8 * 1024 * 1024;

const maxTitleLength = 500;
const maxTextLength = 100_000;

function title(value: unknown): string | undefined {
	const raw = asString(value);
	return raw === undefined ? undefined : sanitizeCloudProjectsText(raw, maxTitleLength);
}

function num(value: unknown): number | undefined {
	return typeof value === 'number' && Number.isFinite(value) ? value : undefined;
}

//#region State, capacity, digest

function bool(value: unknown): boolean | undefined {
	return typeof value === 'boolean' ? value : undefined;
}

export interface ICloudProjectConcurrentWorkers {
	readonly limit?: number;
	readonly source?: string;
	readonly running?: number;
	/** Whether `running` is a complete count. */
	readonly complete?: boolean;
	/** True only when the service says so; it is never computed from the other fields. */
	readonly atCapacity: boolean;
}

function parseConcurrentWorkers(value: unknown): ICloudProjectConcurrentWorkers {
	const record = asRecord(value);
	return { limit: num(record?.limit), source: title(record?.source), running: num(record?.running), complete: bool(record?.complete), atCapacity: record?.atCapacity === true };
}

/** What the service reports about the work in one project. Whether it is stopped is taken from the project itself. */
export interface ICloudProjectState {
	readonly version?: string;
	readonly inProgress?: number;
	readonly inProgressComplete?: boolean;
	readonly repositories: readonly { readonly repositoryId: string; readonly inProgress?: number; readonly workers: ICloudProjectWorkerCounts }[];
	/** The workers of the whole project. */
	readonly workers: ICloudProjectWorkerCounts;
	readonly needsYou?: { readonly cap?: number; readonly count?: number; readonly deferred?: number };
	readonly dailyWorkerCap?: number;
	readonly usage?: { readonly day?: number | string; readonly allocations?: number; readonly remaining?: number };
	readonly concurrentWorkers: ICloudProjectConcurrentWorkers;
}

/** How many workers are in each stage. An unknown count is left out. */
export interface ICloudProjectWorkerCounts {
	readonly live?: number;
	readonly settingUp?: number;
	readonly working?: number;
	readonly needsAnswer?: number;
	readonly unverified?: number;
	readonly complete?: boolean;
}

function parseWorkerCounts(value: unknown): ICloudProjectWorkerCounts {
	// Older shapes sent a single number.
	const record = asRecord(value);
	return { live: num(record?.live) ?? num(value), settingUp: num(record?.settingUp), working: num(record?.working), needsAnswer: num(record?.needsAnswer), unverified: num(record?.unverified), complete: bool(record?.complete) };
}

export function parseCloudProjectState(value: unknown): ICloudProjectState {
	const record = asRecord(value);
	const version = record?.version;
	return {
		version: typeof version === 'string' || typeof version === 'number' ? String(version) : undefined,
		inProgress: num(record?.inProgress),
		inProgressComplete: bool(record?.inProgressComplete),
		repositories: parseCloudProjectsList(record?.repositories, [], entry => {
			const repository = asRecord(entry);
			const repositoryId = asRepositoryId(repository?.repositoryId);
			return repository && repositoryId ? { repositoryId, inProgress: num(repository.inProgress), workers: parseWorkerCounts(repository.workers) } : undefined;
		}),
		workers: parseWorkerCounts(record?.workers),
		needsYou: record?.needsYou ? { cap: num(asRecord(record.needsYou)?.cap), count: num(asRecord(record.needsYou)?.count), deferred: num(asRecord(record.needsYou)?.deferred) } : undefined,
		dailyWorkerCap: num(record?.dailyWorkerCap),
		usage: record?.usage ? { day: num(asRecord(record.usage)?.day) ?? title(asRecord(record.usage)?.day), allocations: num(asRecord(record.usage)?.allocations), remaining: num(asRecord(record.usage)?.remaining) } : undefined,
		concurrentWorkers: parseConcurrentWorkers(record?.concurrentWorkers),
	};
}

export interface ICloudProjectCapacity {
	/** A null limit or count is unknown or unlimited, and is left out rather than shown as zero. */
	readonly ownerConcurrency?: { readonly limit?: number; readonly inUse?: number };
	/** A gate such as a rate limit that holds runs back, and when it is expected to lift. Both are open values. */
	readonly ownerWait?: { readonly gate?: string; readonly resetAt?: string };
	readonly concurrentWorkers: ICloudProjectConcurrentWorkers;
	readonly totals: { readonly queued?: number; readonly waiting?: number; readonly blocked?: number; readonly stalled?: number; readonly held?: number; readonly complete?: boolean };
	readonly repositories: readonly {
		readonly quotaLimiting: boolean;
		readonly quotaResetAt?: string;
		readonly quotaRemaining?: number;
		readonly quotaLimit?: number;
		readonly backlog: { readonly queued?: number; readonly waiting?: number; readonly blocked?: number; readonly more?: boolean; readonly complete?: boolean };
		/** The reasons of the backlog items, open values. */
		readonly backlogReasons: readonly string[];
	}[];
	readonly repositoriesComplete?: boolean;
}

export function parseCloudProjectCapacity(value: unknown): ICloudProjectCapacity {
	const record = asRecord(value);
	const owner = asRecord(record?.ownerConcurrency);
	const wait = asRecord(record?.ownerWait);
	const totals = asRecord(record?.totals);
	return {
		ownerConcurrency: owner ? { limit: num(owner.limit), inUse: num(owner.inUse) } : undefined,
		ownerWait: wait ? { gate: title(wait.gate), resetAt: title(wait.resetAt) } : undefined,
		concurrentWorkers: parseConcurrentWorkers(record?.concurrentWorkers),
		totals: { queued: num(totals?.queued), waiting: num(totals?.waiting), blocked: num(totals?.blocked), stalled: num(totals?.stalled), held: num(totals?.held), complete: bool(totals?.complete) },
		repositories: parseCloudProjectsList(record?.repositories, [], entry => {
			const repository = asRecord(entry);
			if (!repository) {
				return undefined;
			}
			const quota = asRecord(repository.quota);
			const backlog = asRecord(repository.backlog);
			const items = backlog?.items;
			return {
				quotaLimiting: quota?.limiting === true,
				quotaResetAt: title(quota?.resetAt),
				quotaRemaining: num(quota?.remaining),
				quotaLimit: num(quota?.limit),
				backlog: { queued: num(backlog?.queued), waiting: num(backlog?.waiting), blocked: num(backlog?.blocked), more: bool(backlog?.more), complete: bool(backlog?.complete) },
				backlogReasons: parseCloudProjectsList(items, [], item => title(asRecord(item)?.reason)),
			};
		}),
		repositoriesComplete: bool(record?.repositoriesComplete),
	};
}

/** The digest is opaque. Only whether it differs from the previous one matters. */
export interface ICloudProjectDigest {
	readonly fingerprint: string;
}

/** The window and observation time move on every read, so they are left out of the fingerprint. */
const digestVolatileKeys: ReadonlySet<string> = new Set(['since', 'until', 'observedAt']);

export function parseCloudProjectDigest(value: unknown): ICloudProjectDigest {
	return { fingerprint: JSON.stringify(value ?? null, (key, entry) => digestVolatileKeys.has(key) ? undefined : entry) };
}

export interface ICloudProjectLink {
	/** Usually `issue` or `pullRequest`; the set is open. */
	readonly kind: string;
	readonly url: string;
	readonly title?: string;
	readonly number?: number;
	readonly repository?: string;
}

/** One output of a project, such as a pull request it opened. Field names are read leniently. */
export interface ICloudProjectOutput {
	readonly id: string;
	readonly kind: string;
	readonly action?: string;
	readonly text: string;
	readonly createdAt?: string;
	/** The session that reported the output. */
	readonly sessionId?: string;
	/** The repository the output belongs to, resolved from the project's repositories when the service only sent its id. */
	readonly repositoryId?: string;
	readonly repository?: string;
	/** The file or automation the output is about, when the service says so. */
	readonly artifact?: { readonly name: string; readonly tag?: string };
	readonly automation?: { readonly name?: string; readonly id?: string };
	/** Only GitHub links survive parsing. */
	readonly links: readonly ICloudProjectLink[];
}

function url0(record: Record<string, unknown>): string {
	return typeof record.url === 'string' ? record.url : '';
}

/** The label of a known output action in lowercase, such as "opened". An unknown action is shown as the service sent it, without a status look. */
function getKnownActionVerb(action: string): string | undefined {
	switch (action.toLowerCase()) {
		case 'opened': case 'created': return localize('cloudProjects.output.action.opened', "opened");
		case 'merged': return localize('cloudProjects.output.action.merged', "merged");
		case 'closed': return localize('cloudProjects.output.action.closed', "closed");
		case 'reopened': return localize('cloudProjects.output.action.reopened', "reopened");
		case 'updated': return localize('cloudProjects.output.action.updated', "updated");
		case 'commented': return localize('cloudProjects.output.action.commented', "commented");
		case 'reviewed': return localize('cloudProjects.output.action.reviewed', "reviewed");
		default: return undefined;
	}
}

/** The label of an output action, with a capital letter. Unknown actions are shown as they are. */
export function describeCloudProjectOutputAction(action: string): string {
	const verb = getKnownActionVerb(action);
	return verb ? verb.charAt(0).toUpperCase() + verb.slice(1) : action;
}

function describeKind(kind: string, plural: boolean): string {
	switch (kind.toLowerCase().replace(/[_\s-]/gu, '')) {
		case 'pullrequest': return plural ? localize('cloudProjects.kind.pullRequests', "Pull requests") : localize('cloudProjects.kind.pullRequest', "Pull request");
		case 'issue': return plural ? localize('cloudProjects.kind.issues', "Issues") : localize('cloudProjects.kind.issue', "Issue");
		case 'commit': return plural ? localize('cloudProjects.kind.commits', "Commits") : localize('cloudProjects.kind.commit', "Commit");
		case 'review': return plural ? localize('cloudProjects.kind.reviews', "Reviews") : localize('cloudProjects.kind.review', "Review");
		case 'comment': return plural ? localize('cloudProjects.kind.comments', "Comments") : localize('cloudProjects.kind.comment', "Comment");
		case 'worker': return plural ? localize('cloudProjects.kind.workers', "Workers") : localize('cloudProjects.kind.worker', "Worker");
		default: {
			// An unknown kind is split into words, so a name such as "designDoc" reads as "Design doc".
			const words = kind.replace(/([a-z\d])([A-Z])/gu, '$1 $2').replace(/[_-]+/gu, ' ').trim().toLowerCase();
			return words ? words.charAt(0).toUpperCase() + words.slice(1) : localize('cloudProjects.kind.other', "Other");
		}
	}
}

/** One line of the counts: what was counted and how many, such as "Pull requests opened: 3". */
export function describeCloudProjectCount(entry: { readonly kind: string; readonly action: string; readonly outputs: number }): string {
	const action = getKnownActionVerb(entry.action) ?? (entry.action === 'unknown' ? undefined : entry.action);
	const noun = describeKind(entry.kind === 'unknown' ? '' : entry.kind, entry.outputs !== 1);
	return localize('cloudProjects.overview.countEntry', "{0}: {1}", action ? localize('cloudProjects.overview.countKindAction', "{0} {1}", noun, action) : noun, entry.outputs);
}

/** The lines of the counts. When the parts do not reach the total, the rest is listed as other outputs. */
export function getCloudProjectCountLines(counts: Pick<ICloudProjectOutputCounts, 'total' | 'byKindAction'>): readonly string[] {
	const lines = counts.byKindAction.map(describeCloudProjectCount);
	const listed = counts.byKindAction.reduce((sum, entry) => sum + entry.outputs, 0);
	if (counts.total !== undefined && counts.total > listed) {
		lines.push(localize('cloudProjects.overview.countOther', "Other outputs: {0}", counts.total - listed));
	}
	return lines;
}

/** The text of a link: its title, else "Pull request #42" or "Issue #7" from the address, else the address. */
export function getCloudProjectLinkLabel(url: string, linkTitle?: string): string {
	if (linkTitle) {
		return linkTitle;
	}
	const match = /\/(?<type>pull|issues)\/(?<number>\d+)/u.exec(url);
	if (!match?.groups) {
		return url;
	}
	return match.groups.type === 'pull' ? localize('cloudProjects.link.pullRequest', "Pull request #{0}", match.groups.number) : localize('cloudProjects.link.issue', "Issue #{0}", match.groups.number);
}

/** A readable label for an output that has no title, such as "Pull request #18 opened". */
function describeOutput(kind: string, action: string | undefined, url: string | undefined): string {
	const number = url ? /\/(?:pull|issues)\/(?<number>\d+)/.exec(url)?.groups?.number : undefined;
	const noun = kind === 'pullRequest' || kind === 'pull_request' ? localize('cloudProjects.output.pullRequest', "Pull request") : kind === 'issue' ? localize('cloudProjects.output.issue', "Issue") : kind;
	const label = number ? `${noun} #${number}` : noun;
	return action ? localize('cloudProjects.output.labelWithAction', "{0} {1}", label, getKnownActionVerb(action) ?? action) : label;
}

/** The `owner/name` in an `https://github.com/owner/name/pull/1` or `/issues/1` address; any other address gives `undefined`. */
export function getCloudProjectRepositoryFromUrl(url: string | undefined): string | undefined {
	const checked = sanitizeGitHubUrl(url);
	const match = checked ? /^\/(?<owner>[A-Za-z0-9](?:[A-Za-z0-9-]{0,38}))\/(?<name>[A-Za-z0-9._-]{1,100})\/(?:pull|issues)\/\d+\/?$/u.exec(new URL(checked).pathname) : undefined;
	return match?.groups ? `${match.groups.owner}/${match.groups.name}` : undefined;
}

/** The number in a GitHub issue or pull request address. */
function getNumberFromUrl(url: string | undefined): number | undefined {
	const match = url ? /\/(?:pull|issues)\/(?<number>\d+)(?:[/?#]|$)/u.exec(url) : undefined;
	return match?.groups ? Number(match.groups.number) : undefined;
}

function parseOutputArtifact(value: unknown): ICloudProjectOutput['artifact'] {
	const record = asRecord(value);
	const name = typeof value === 'string' ? title(value) : title(record?.name);
	return name ? { name, tag: title(record?.tag) } : undefined;
}

function parseOutputAutomation(value: unknown): ICloudProjectOutput['automation'] {
	const record = asRecord(value);
	const name = typeof value === 'string' ? title(value) : title(record?.name ?? record?.title);
	const id = title(record?.automationId ?? record?.id);
	return name || id ? { name, id } : undefined;
}

/** What an output is about when it has no title, such as "Report notes.md" or "Automation Weekly review". */
function describeOutputSubject(artifact: ICloudProjectOutput['artifact'], automation: ICloudProjectOutput['automation']): string | undefined {
	if (artifact) {
		return localize('cloudProjects.output.artifact', "File {0}", artifact.name);
	}
	return automation?.name ? localize('cloudProjects.output.automation', "Automation {0}", automation.name) : undefined;
}

/** The place of an output on GitHub, such as "octo/aster-editor#42". */
export function describeCloudProjectOutputSource(output: Pick<ICloudProjectOutput, 'repository' | 'links'>): string | undefined {
	const link = output.links[0];
	const repository = link?.repository ?? output.repository;
	if (!repository) {
		return undefined;
	}
	return link?.number !== undefined ? localize('cloudProjects.output.source', "{0}#{1}", repository, link.number) : repository;
}

export function parseCloudProjectOutput(value: unknown): ICloudProjectOutput | undefined {
	const record = asRecord(value);
	if (!record) {
		return undefined;
	}
	const createdAt = title(record.reportedAt ?? record.createdAt);
	// A row without an id keeps a key built from its link and time.
	const id = asRepositoryId(record.outputId ?? record.id) ?? ((url0(record) || createdAt) ? `${url0(record)}@${createdAt ?? ''}` : undefined);
	if (!id) {
		return undefined;
	}
	const kind = title(record.kind) ?? 'unknown';
	const url = sanitizeGitHubUrl(record.url);
	const action = title(record.action);
	const repositoryId = asRepositoryId(record.repositoryId);
	// Without a repository the address of a pull request or issue still names it.
	const repository = title(record.repository) ?? (repositoryId === undefined && /^(?:pull_?request|issue)$/iu.test(kind) ? getCloudProjectRepositoryFromUrl(url) : undefined);
	const artifact = parseOutputArtifact(record.artifact);
	const automation = parseOutputAutomation(record.automation);
	const links: ICloudProjectLink[] = url ? [{ kind, url, title: title(record.title), number: num(record.number) ?? getNumberFromUrl(url), repository }] : [];
	return {
		id,
		kind,
		action,
		text: sanitizeCloudProjectsText(asString(record.title) ?? asString(record.summary) ?? asString(record.text) ?? describeOutputSubject(artifact, automation) ?? describeOutput(kind, action, url), maxTextLength),
		createdAt,
		sessionId: title(record.reportedBySessionId),
		repositoryId,
		repository,
		artifact,
		automation,
		links,
	};
}

/** A page of outputs. `partial` means the service could not list everything. */
export interface ICloudProjectOutputsPage extends ICloudProjectsPage<ICloudProjectOutput> {
	readonly partial: boolean;
}

export function parseCloudProjectOutputsPage(value: unknown): ICloudProjectOutputsPage {
	return { ...parseCloudProjectsPage(value, ['items', 'outputs'], parseCloudProjectOutput), partial: asRecord(value)?.partial === true };
}

/** Counts of outputs, for a chart. The shape of the per-bucket counts is not verified, so only numbers are kept. */
export interface ICloudProjectOutputCounts {
	readonly total?: number;
	readonly byKindAction: readonly { readonly kind: string; readonly action: string; readonly outputs: number }[];
	readonly buckets: readonly { readonly start: string; readonly counts: Readonly<Record<string, number>> }[];
	readonly partial: boolean;
}

export function parseCloudProjectOutputCounts(value: unknown): ICloudProjectOutputCounts {
	const aggregation = asRecord(asRecord(value)?.aggregation);
	const totals = asRecord(aggregation?.totals);
	return {
		total: num(totals?.outputs),
		byKindAction: parseCloudProjectsList(totals?.byKindAction, [], entry => {
			const record = asRecord(entry);
			const outputs = num(record?.outputs);
			return record && outputs !== undefined ? { kind: title(record.kind) ?? 'unknown', action: title(record.action) ?? 'unknown', outputs } : undefined;
		}),
		buckets: parseCloudProjectsList(aggregation?.buckets, [], entry => {
			const record = asRecord(entry);
			const start = title(record?.start);
			if (!record || !start) {
				return undefined;
			}
			const counts = asRecord(record.counts);
			return { start, counts: counts ? Object.fromEntries(Object.entries(counts).flatMap(([key, count]) => typeof count === 'number' && Number.isFinite(count) ? [[key, count]] : [])) : {} };
		}),
		partial: asRecord(aggregation?.coverage)?.partial === true,
	};
}

/** One day of the output chart. */
export interface ICloudProjectChartDay {
	/** The local date, `YYYY-MM-DD`. */
	readonly date: string;
	readonly outputs: number;
}

/**
 * The days of the output chart, read leniently from the buckets: buckets of the same day are added, and the value of a bucket
 * is its `outputs` or `total` number when it has one, else the sum of the numbers in its counts. Returns `undefined` when no bucket can be read, so the caller falls back to the totals.
 */
export function getCloudProjectChartDays(counts: ICloudProjectOutputCounts): readonly ICloudProjectChartDay[] | undefined {
	const days = new Map<string, number>();
	for (const bucket of counts.buckets) {
		const time = Date.parse(bucket.start);
		const values = Object.values(bucket.counts);
		if (Number.isNaN(time) || values.length === 0) {
			continue;
		}
		const start = new Date(time);
		const date = `${start.getFullYear()}-${String(start.getMonth() + 1).padStart(2, '0')}-${String(start.getDate()).padStart(2, '0')}`;
		// A total next to per-action numbers would double the bar, so a total is used alone when there is one.
		const total = bucket.counts.outputs ?? bucket.counts.total;
		days.set(date, (days.get(date) ?? 0) + Math.max(0, total ?? values.reduce((sum, value) => sum + Math.max(0, value), 0)));
	}
	return days.size === 0 ? undefined : [...days].sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0).map(([date, outputs]) => ({ date, outputs }));
}

//#endregion

//#region Artifacts

/**
 * A file in the library. `tag`, `name` and `etag` are the values the service sent, unchanged, because they address the
 * file; sanitize them only for display.
 */
export interface ICloudProjectArtifact {
	readonly tag: string;
	readonly name: string;
	readonly etag?: string;
	/** `saved` is in the library; `reported` was reported by an agent; `missing` could not be saved. */
	readonly state: 'saved' | 'reported' | 'missing';
	/** Why a missing file was not saved. An open value. */
	readonly reason?: string;
	readonly size?: number;
	/** The limit a missing file exceeded. */
	readonly maxBytes?: number;
	readonly createdAt?: string;
	readonly updatedAt?: string;
	/** The session that reported or saved the file. */
	readonly sessionId?: string;
}

/** A sentence for a file that could not be saved. The reason code is never shown as it is; `limit` is the size limit as text. */
export function describeCloudProjectArtifactNotSaved(reason: string | undefined, limit?: string): string {
	if (reason?.toLowerCase().replace(/[_\s-]/gu, '') === 'toolarge') {
		return limit ? localize('cloudProjects.library.tooLargeLimit', "Not saved because it is larger than {0}.", limit) : localize('cloudProjects.library.tooLarge', "Not saved because it is too large.");
	}
	return localize('cloudProjects.library.notSavedGeneric', "Not saved.");
}

function raw(value: unknown): string | undefined {
	return typeof value === 'string' && value !== '' ? value : undefined;
}

function parseArtifactRow(value: unknown, pageTag: string | undefined, state: ICloudProjectArtifact['state']): ICloudProjectArtifact | undefined {
	const record = asRecord(value);
	// Saved files take the tag of the page; reported ones carry their own.
	const tag = state === 'reported' ? raw(record?.tag) : pageTag ?? raw(record?.tag);
	const name = raw(record?.name);
	if (!record || !name || (tag === undefined && state !== 'missing')) {
		return undefined;
	}
	return {
		tag: tag ?? '',
		name,
		etag: raw(record.etag),
		state,
		reason: title(record.reason),
		size: num(record.size),
		maxBytes: num(record.maxBytes),
		createdAt: title(record.createdAt) ?? title(record.reportedAt),
		updatedAt: title(record.updatedAt),
		sessionId: title(record.reportedBySessionId ?? record.sourceSessionId),
	};
}

/** Parses one page of the library. The cursor is `cursor`, or `nextCursor`. Null lists are empty. */
export function parseCloudProjectArtifactPage(value: unknown): ICloudProjectsPage<ICloudProjectArtifact> {
	const record = asRecord(value);
	const pageTag = raw(record?.tag);
	const rows = (key: string, state: ICloudProjectArtifact['state']) => parseCloudProjectsList(record?.[key], [], entry => parseArtifactRow(entry, pageTag, state));
	return {
		items: [...rows('artifacts', 'saved'), ...rows('reported', 'reported'), ...rows('missing', 'missing')],
		nextCursor: raw(record?.cursor) ?? raw(record?.nextCursor),
	};
}

const typesByExtension: Readonly<Record<string, string>> = {
	md: 'text/markdown', markdown: 'text/markdown', txt: 'text/plain', log: 'text/plain', json: 'application/json', csv: 'text/csv',
	html: 'text/html', htm: 'text/html', svg: 'image/svg+xml', pdf: 'application/pdf',
	png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp',
};

/** The type a file name suggests, for listing it. The type of the bytes decides how it is opened. */
export function getCloudProjectArtifactTypeFromName(name: string): string | undefined {
	const dot = name.lastIndexOf('.');
	return dot < 0 ? undefined : typesByExtension[name.slice(dot + 1).toLowerCase()];
}

/** Whether the listed etag and the one the download answered with name the same version. Missing values match. */
export function isSameArtifactVersion(listed: string | undefined, served: string | undefined): boolean {
	if (!listed || !served) {
		return true;
	}
	const normalize = (etag: string) => etag.trim().replace(/^W\//u, '').replace(/^"|"$/gu, '');
	return normalize(listed) === normalize(served);
}

/** How a downloaded artifact is presented. Anything not known to be safe is only saved, never rendered. */
export const enum CloudProjectArtifactPresentation {
	/** Shown as sanitized text. */
	Text = 'text',
	Markdown = 'markdown',
	/** Shown as its source and never rendered. */
	HtmlSource = 'htmlSource',
	Image = 'image',
	/** Not previewed. */
	Download = 'download',
}

const imageSignatures: Readonly<Record<string, (bytes: Uint8Array) => boolean>> = {
	'image/png': bytes => startsWith(bytes, [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]),
	'image/jpeg': bytes => startsWith(bytes, [0xFF, 0xD8, 0xFF]),
	'image/gif': bytes => startsWith(bytes, [0x47, 0x49, 0x46, 0x38]),
	'image/webp': bytes => startsWith(bytes, [0x52, 0x49, 0x46, 0x46]) && startsWith(bytes.subarray(8), [0x57, 0x45, 0x42, 0x50]),
};

function startsWith(bytes: Uint8Array, prefix: readonly number[]): boolean {
	return bytes.length >= prefix.length && prefix.every((value, index) => bytes[index] === value);
}

/** The media type without parameters, lowercased. */
export function normalizeContentType(contentType: string | undefined): string {
	return (contentType ?? '').split(';')[0].trim().toLowerCase();
}

/**
 * Decides how to present content from its declared type. Only PNG, JPEG, GIF and WebP are images, and only when the
 * bytes start like that format. SVG is never an image and HTML is only ever shown as source.
 */
export function classifyCloudProjectArtifact(contentType: string | undefined, bytes?: Uint8Array): CloudProjectArtifactPresentation {
	const type = normalizeContentType(contentType);
	const signature = imageSignatures[type];
	if (signature) {
		return !bytes || signature(bytes) ? CloudProjectArtifactPresentation.Image : CloudProjectArtifactPresentation.Download;
	}
	if (type === 'text/html' || type === 'application/xhtml+xml') {
		return CloudProjectArtifactPresentation.HtmlSource;
	}
	if (type === 'text/markdown' || type === 'text/x-markdown') {
		return CloudProjectArtifactPresentation.Markdown;
	}
	if (type.includes('svg') || type === 'text/xml' || type === 'application/xml') {
		return CloudProjectArtifactPresentation.Download;
	}
	if (type.startsWith('text/') || type === 'application/json' || type.endsWith('+json')) {
		return CloudProjectArtifactPresentation.Text;
	}
	return CloudProjectArtifactPresentation.Download;
}

/** The result of downloading an artifact, with the presentation already decided. */
export interface ICloudProjectArtifactContent {
	readonly presentation: CloudProjectArtifactPresentation;
	readonly contentType: string;
	readonly bytes: Uint8Array;
	/** Sanitized text for the text based presentations. */
	readonly text?: string;
}

/** Applies the size cap and decides the presentation. The text is sanitized and bounded. */
export function createCloudProjectArtifactContent(bytes: Uint8Array, contentType: string | undefined, name?: string): ICloudProjectArtifactContent {
	// A missing or generic type falls back to what the file name suggests.
	const declared = normalizeContentType(contentType);
	if (name && (!declared || declared === 'application/octet-stream' || declared === 'binary/octet-stream')) {
		contentType = getCloudProjectArtifactTypeFromName(name) ?? contentType;
	}
	if (bytes.byteLength > CLOUD_PROJECTS_MAX_ARTIFACT_BYTES) {
		throw new RangeError('The artifact is larger than the download limit.');
	}
	const presentation = classifyCloudProjectArtifact(contentType, bytes);
	const isText = presentation === CloudProjectArtifactPresentation.Text || presentation === CloudProjectArtifactPresentation.Markdown || presentation === CloudProjectArtifactPresentation.HtmlSource;
	return {
		presentation,
		contentType: normalizeContentType(contentType) || 'application/octet-stream',
		bytes,
		text: isText ? sanitizeCloudProjectsText(new TextDecoder('utf-8').decode(bytes), CLOUD_PROJECTS_MAX_ARTIFACT_BYTES) : undefined,
	};
}

//#endregion
