/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { asRecord, asString, createCloudProjectsCommandId, ICloudProjectRepository } from './cloudProjects.js';
import { CloudProjectsApiClient } from './cloudProjectsApi.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { sanitizeCloudProjectsText } from './cloudProjectsDataModels.js';
import { cloudProjectsPaths } from './cloudProjectsPaths.js';
import { CloudProjectsWriteStatus, ICloudProjectsWriteUi, runCloudProjectsWrite } from './cloudProjectsWriteRunner.js';

const alreadyAppliedCode = 'kit_already_applied';
const personTokenRequiredCode = 'person_token_required';

/** A starter template: a ready-made set of automations that can be added to a repository of a project. */
export interface ICloudProjectTemplate {
	readonly id: string;
	readonly version: string;
	readonly title: string;
	readonly description: string;
	/** What the template adds, in words, as far as the service described it. */
	readonly adds: readonly string[];
}

/**
 * Keeps the command identifiers of template requests that were not confirmed, per repository, for each template and
 * choice of enabling. The repositories chosen are not part of the key, so choosing fewer repositories later still
 * repeats the same request for a repository whose result was unknown.
 */
export class CloudProjectTemplateCommandIds {

	private readonly _byTemplate = new Map<string, Map<string, string>>();

	get(template: ICloudProjectTemplate, enable: boolean): Map<string, string> {
		const key = `${template.id}|${enable}`;
		let ids = this._byTemplate.get(key);
		if (!ids) {
			ids = new Map();
			this._byTemplate.set(key, ids);
		}
		return ids;
	}
}

/** What applying a template to one repository asks for. Only `enable` is always sent. */
export interface ICloudProjectTemplateApplyRequest {
	readonly commandId: string;
	readonly repository: ICloudProjectRepository;
	/** Whether the automations of the template start running. */
	readonly enable: boolean;
	/** Sent only when the person chose it. */
	readonly autonomy?: string;
	/** Sent only when the person chose it. */
	readonly mergeGrant?: boolean;
}

export interface ICloudProjectTemplatesProvider {
	list(): Promise<readonly ICloudProjectTemplate[]>;
	/** Applies one template to one repository. Sending the same command again after an unknown outcome is safe. */
	apply(projectId: string, templateId: string, request: ICloudProjectTemplateApplyRequest): Promise<void>;
}

function collectNames(value: unknown, limit = 12): string[] {
	const names: string[] = [];
	const add = (name: string | undefined) => {
		const text = name ? sanitizeCloudProjectsText(name, 80) : '';
		if (text && names.length < limit && !names.includes(text)) {
			names.push(text);
		}
	};
	const entries = Array.isArray(value) ? value : (asRecord(value) ? Object.keys(value as object) : []);
	for (const entry of entries) {
		const record = asRecord(entry);
		add(typeof entry === 'string' ? entry : asString(record?.title) ?? asString(record?.label) ?? asString(record?.name) ?? asString(record?.id));
	}
	return names;
}

function parseTemplate(value: unknown): ICloudProjectTemplate | undefined {
	const record = asRecord(value);
	const id = asString(record?.id);
	if (!record || !id || record.catalog === false) {
		return undefined;
	}
	const version = record.version;
	return {
		id,
		version: typeof version === 'string' ? version : typeof version === 'number' ? String(version) : '',
		title: sanitizeCloudProjectsText(asString(record.title) ?? asString(record.name) ?? id, 120),
		description: sanitizeCloudProjectsText(asString(record.description) ?? '', 600),
		adds: collectNames(record.lanes),
	};
}

/** Reads the templates the service offers. An entry that cannot be read, or that is not meant for the catalog, is left out and never hides the others. */
export function parseCloudProjectTemplates(body: unknown): readonly ICloudProjectTemplate[] {
	const record = asRecord(body);
	const entries = Array.isArray(body) ? body : Array.isArray(record?.kits) ? record.kits : Array.isArray(record?.items) ? record.items : [];
	const templates: ICloudProjectTemplate[] = [];
	for (const entry of entries) {
		const template = parseTemplate(entry);
		if (template && !templates.some(candidate => candidate.id === template.id)) {
			templates.push(template);
		}
	}
	return templates;
}

/**
 * The form of a repository in an apply request. The service's accepted format (owner/name or a numeric id) is not
 * confirmed, so this is the only place that decides it.
 */
export function formatCloudProjectTemplateRepository(repository: ICloudProjectRepository): string {
	return repository.fullName || repository.repositoryId;
}

export function buildCloudProjectTemplateApplyBody(request: ICloudProjectTemplateApplyRequest): Record<string, unknown> {
	return {
		commandId: request.commandId,
		repository: formatCloudProjectTemplateRepository(request.repository),
		...(request.autonomy !== undefined ? { autonomy: request.autonomy } : {}),
		...(request.mergeGrant !== undefined ? { mergeGrant: request.mergeGrant } : {}),
		enable: request.enable,
	};
}

export class CloudProjectTemplatesClient implements ICloudProjectTemplatesProvider {

	constructor(private readonly _api: CloudProjectsApiClient) { }

	async list(): Promise<readonly ICloudProjectTemplate[]> {
		return parseCloudProjectTemplates(await this._api.get<unknown>(cloudProjectsPaths.factoryKits()));
	}

	async apply(projectId: string, templateId: string, request: ICloudProjectTemplateApplyRequest): Promise<void> {
		await this._api.write(cloudProjectsPaths.factoryKitApply(projectId, templateId), buildCloudProjectTemplateApplyBody(request));
	}
}

export const enum CloudProjectTemplateApplyStatus {
	Applied = 'applied',
	/** Already set up for this repository. This is information, not a failure. */
	AlreadyApplied = 'alreadyApplied',
	/** The service needs a person's sign-in that VS Code cannot give yet. */
	NeedsWeb = 'needsWeb',
	Failed = 'failed',
	/** The service may have applied it and the person chose not to check again. */
	Unknown = 'unknown',
	/** Not tried, because an earlier repository showed it cannot work from here. */
	NotAttempted = 'notAttempted',
}

export interface ICloudProjectTemplateApplyResult {
	readonly repository: ICloudProjectRepository;
	readonly status: CloudProjectTemplateApplyStatus;
	/** Why it did not work, when it did not. */
	readonly message?: string;
}

/**
 * Applies a template to each repository, one request each. Every repository has its own command identifier that
 * stays the same when a request is sent again after an unknown outcome. The result of each repository is reported
 * separately, so a partial success is visible.
 */
export async function applyCloudProjectTemplate(
	provider: ICloudProjectTemplatesProvider,
	ui: ICloudProjectsWriteUi,
	projectId: string,
	template: ICloudProjectTemplate,
	repositories: readonly ICloudProjectRepository[],
	options: { readonly enable: boolean; readonly autonomy?: string; readonly mergeGrant?: boolean },
	/** Command identifiers by repository, so a later call can repeat what was not confirmed. */
	commandIds: Map<string, string> = new Map(),
): Promise<readonly ICloudProjectTemplateApplyResult[]> {
	const results: ICloudProjectTemplateApplyResult[] = [];
	let needsWeb: string | undefined;
	for (const repository of repositories) {
		if (needsWeb !== undefined) {
			results.push({ repository, status: CloudProjectTemplateApplyStatus.NotAttempted });
			continue;
		}
		let commandId = commandIds.get(repository.repositoryId);
		if (!commandId) {
			commandId = createCloudProjectsCommandId();
			commandIds.set(repository.repositoryId, commandId);
		}
		let message: string | undefined;
		const collecting: ICloudProjectsWriteUi = {
			confirmRetryAfterUnknownOutcome: label => ui.confirmRetryAfterUnknownOutcome(label),
			showError: text => { message = text; },
		};
		const outcome = await runCloudProjectsWrite<CloudProjectTemplateApplyStatus>(collecting, template.title, async id => {
			try {
				await provider.apply(projectId, template.id, { commandId: id, repository, enable: options.enable, autonomy: options.autonomy, mergeGrant: options.mergeGrant });
				return CloudProjectTemplateApplyStatus.Applied;
			} catch (error) {
				if (error instanceof CloudProjectsApiError && error.code === alreadyAppliedCode) {
					return CloudProjectTemplateApplyStatus.AlreadyApplied;
				}
				if (error instanceof CloudProjectsApiError && error.code === personTokenRequiredCode) {
					needsWeb = error.message;
					return CloudProjectTemplateApplyStatus.NeedsWeb;
				}
				throw error;
			}
		}, commandId);
		if (outcome.status === CloudProjectsWriteStatus.Succeeded) {
			if (outcome.value !== CloudProjectTemplateApplyStatus.Unknown) {
				commandIds.delete(repository.repositoryId);
			}
			results.push({ repository, status: outcome.value, message: outcome.value === CloudProjectTemplateApplyStatus.NeedsWeb ? needsWeb : undefined });
		} else {
			// A write that may have been applied keeps its identifier, so applying again sends the same command.
			if (outcome.status !== CloudProjectsWriteStatus.Unknown) {
				commandIds.delete(repository.repositoryId);
			}
			results.push({ repository, status: outcome.status === CloudProjectsWriteStatus.Unknown ? CloudProjectTemplateApplyStatus.Unknown : CloudProjectTemplateApplyStatus.Failed, message });
		}
	}
	return results;
}

/** The result of each repository in words, and whether the whole run needs attention. */
export function describeCloudProjectTemplateResults(template: ICloudProjectTemplate, results: readonly ICloudProjectTemplateApplyResult[]): { readonly lines: readonly string[]; readonly needsAttention: boolean } {
	const lines = results.map(result => {
		const name = sanitizeCloudProjectsText(result.repository.fullName || result.repository.repositoryId, 120);
		switch (result.status) {
			case CloudProjectTemplateApplyStatus.Applied:
				return localize('cloudProjects.templates.result.applied', "{0}: added.", name);
			case CloudProjectTemplateApplyStatus.AlreadyApplied:
				return localize('cloudProjects.templates.result.alreadyApplied', "{0}: already set up. Nothing changed.", name);
			case CloudProjectTemplateApplyStatus.NeedsWeb:
				return localize('cloudProjects.templates.result.needsWeb', "{0}: {1}", name, result.message ?? localize('cloudProjects.templates.needsWeb', "This can't be done from VS Code yet. Use the web."));
			case CloudProjectTemplateApplyStatus.Unknown:
				return localize('cloudProjects.templates.result.unknown', "{0}: the result is unknown. Add the template again to check; the same request is sent.", name);
			case CloudProjectTemplateApplyStatus.NotAttempted:
				return localize('cloudProjects.templates.result.notAttempted', "{0}: not tried.", name);
			default:
				return localize('cloudProjects.templates.result.failed', "{0}: not added. {1}", name, result.message ?? '');
		}
	});
	const needsAttention = results.some(result => result.status !== CloudProjectTemplateApplyStatus.Applied && result.status !== CloudProjectTemplateApplyStatus.AlreadyApplied);
	return { lines: [localize('cloudProjects.templates.result.title', "Template \"{0}\"", template.title), ...lines], needsAttention };
}

/** A template list for sample mode, with an entry the service would keep out of the catalog. */
export class CloudProjectTemplatesMock implements ICloudProjectTemplatesProvider {

	private readonly _applied = new Set<string>();

	/** @param _onApplied Lets the sample automations show what the template added. */
	constructor(private readonly _onApplied: (template: ICloudProjectTemplate, repository: ICloudProjectRepository, enable: boolean) => void) { }

	private readonly _templates: readonly ICloudProjectTemplate[] = parseCloudProjectTemplates([
		{ id: 'issue-triage', version: '1', title: 'Issue triage', description: 'Labels new issues and asks for missing details.', lanes: [{ title: 'Daily triage' }] },
		{ id: 'dependency-care', version: '2', title: 'Dependency care', description: 'Reviews outdated dependencies every week.', lanes: ['Weekly dependency review', 'Security alerts'] },
		{ id: 'internal-only', version: '1', title: 'Hidden', catalog: false },
	]);

	async list(): Promise<readonly ICloudProjectTemplate[]> {
		return this._templates;
	}

	async apply(_projectId: string, templateId: string, request: ICloudProjectTemplateApplyRequest): Promise<void> {
		const template = this._templates.find(candidate => candidate.id === templateId);
		if (!template) {
			throw new CloudProjectsApiError('The template was not found.', 'not_found', 404, false);
		}
		const key = `${templateId}:${request.repository.repositoryId}`;
		if (this._applied.has(key)) {
			throw new CloudProjectsApiError('This template is already set up for the repository.', alreadyAppliedCode, 409, false);
		}
		this._applied.add(key);
		this._onApplied(template, request.repository, request.enable);
	}
}
