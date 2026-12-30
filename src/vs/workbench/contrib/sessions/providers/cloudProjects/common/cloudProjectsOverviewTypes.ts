/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { asRecord, asRepositoryId, asString } from './cloudProjects.js';
import { parseCloudProjectsList, parseCloudProjectsPage, sanitizeCloudProjectsText, sanitizeGitHubUrl } from './cloudProjectsDataModels.js';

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

/** What the service reports about one project. Values are open: unknown ones are kept and shown generically. */
export interface ICloudProjectState {
	readonly status?: string;
	readonly stopped: boolean;
	/** `undefined` when the service did not say. */
	readonly coordinatorStarted?: boolean;
}

export function parseCloudProjectState(value: unknown): ICloudProjectState {
	const record = asRecord(value);
	const status = title(record?.status);
	const coordinator = asRecord(record?.coordinator);
	return {
		status,
		stopped: record?.stopped === true || status === 'stopped',
		coordinatorStarted: typeof coordinator?.started === 'boolean' ? coordinator.started : typeof record?.coordinatorStarted === 'boolean' ? record.coordinatorStarted : undefined,
	};
}

export interface ICloudProjectCapacity {
	readonly running?: number;
	readonly limit?: number;
	/** True when `concurrentWorkers.atCapacity` is true; nothing else decides it. */
	readonly atCapacity: boolean;
}

export function parseCloudProjectCapacity(value: unknown): ICloudProjectCapacity {
	const workers = asRecord(asRecord(value)?.concurrentWorkers);
	return { running: num(workers?.running), limit: num(workers?.limit), atCapacity: workers?.atCapacity === true };
}

export interface ICloudProjectLink {
	/** Usually `issue` or `pullRequest`; the set is open. */
	readonly kind: string;
	readonly url: string;
	readonly title?: string;
	readonly number?: number;
	readonly repository?: string;
}

/** One entry of what happened in a project. */
export interface ICloudProjectReceipt {
	readonly id: string;
	readonly kind: string;
	readonly text: string;
	readonly createdAt?: string;
	readonly sessionId?: string;
	/** Only GitHub links survive parsing. */
	readonly links: readonly ICloudProjectLink[];
}

function parseLink(value: unknown): ICloudProjectLink | undefined {
	const record = asRecord(value);
	const url = sanitizeGitHubUrl(record?.url);
	if (!record || !url) {
		return undefined;
	}
	return { kind: title(record.kind) ?? 'link', url, title: title(record.title), number: num(record.number), repository: title(record.repository) };
}

export function parseCloudProjectReceipt(value: unknown): ICloudProjectReceipt | undefined {
	const record = asRecord(value);
	const id = asRepositoryId(record?.receiptId ?? record?.id);
	if (!record || !id) {
		return undefined;
	}
	const links = parseCloudProjectsList(record.links, [], parseLink);
	const ownUrl = sanitizeGitHubUrl(record.url);
	if (ownUrl && !links.some(link => link.url === ownUrl)) {
		links.push({ kind: title(record.kind) ?? 'link', url: ownUrl, title: title(record.title), number: num(record.number), repository: title(record.repository) });
	}
	return {
		id,
		kind: title(record.kind) ?? 'unknown',
		text: sanitizeCloudProjectsText(asString(record.summary) ?? asString(record.text) ?? asString(record.title) ?? '', maxTextLength),
		createdAt: title(record.createdAt),
		sessionId: title(record.sessionId),
		links,
	};
}

export function parseCloudProjectReceiptPage(value: unknown) {
	return parseCloudProjectsPage(value, ['receipts', 'items'], parseCloudProjectReceipt);
}

/** What changed since the overview was last looked at. */
export interface ICloudProjectDigest {
	readonly summary?: string;
	readonly items: readonly ICloudProjectReceipt[];
}

export function parseCloudProjectDigest(value: unknown): ICloudProjectDigest {
	const summary = asString(asRecord(value)?.summary);
	return { summary: summary === undefined ? undefined : sanitizeCloudProjectsText(summary, maxTextLength), items: parseCloudProjectsList(value, ['items', 'receipts'], parseCloudProjectReceipt) };
}

/** The number of inbox items waiting for the user, per project, from the inbox summary. */
export function parseCloudProjectNeedsYou(value: unknown, projectId: string): number {
	const entry = parseCloudProjectsList(value, ['projects'], candidate => asRecord(candidate)).find(record => asRepositoryId(record.projectId ?? record.id) === projectId);
	return Math.max(0, Math.trunc(num(entry?.open) ?? 0));
}

//#endregion

//#region Artifacts

export interface ICloudProjectArtifact {
	/** With the name, addresses the artifact for download; neither is scoped to a project. */
	readonly tag: string;
	readonly name: string;
	readonly etag?: string;
	readonly contentType?: string;
	readonly bytes?: number;
	readonly createdAt?: string;
	readonly sessionId?: string;
}

export function parseCloudProjectArtifact(value: unknown): ICloudProjectArtifact | undefined {
	const record = asRecord(value);
	const tag = title(record?.tag);
	const name = title(record?.name);
	if (!record || !tag || !name) {
		return undefined;
	}
	return {
		tag, name,
		etag: title(record.etag),
		contentType: title(record.contentType),
		bytes: num(record.bytes) ?? num(record.size),
		createdAt: title(record.createdAt) ?? title(record.updatedAt),
		sessionId: title(record.sessionId),
	};
}

export function parseCloudProjectArtifactPage(value: unknown) {
	return parseCloudProjectsPage(value, ['artifacts', 'items'], parseCloudProjectArtifact);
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
export function createCloudProjectArtifactContent(bytes: Uint8Array, contentType: string | undefined): ICloudProjectArtifactContent {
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
