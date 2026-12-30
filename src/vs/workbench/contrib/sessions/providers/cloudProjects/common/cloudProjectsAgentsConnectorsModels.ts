/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CloudProjectsApiError } from './cloudProjectsApiError.js';

/** The most UTF-8 bytes the instructions of a built-in agent may hold. */
export const CLOUD_PROJECT_AGENT_PROMPT_MAX_BYTES = 24000;

/** A built-in agent of a project. Every field but the role is optional because the answer is read leniently. */
export interface ICloudProjectSystemAgent {
	readonly role: string;
	readonly name?: string;
	readonly description?: string;
	/** Undefined when the service did not say; it is never assumed. */
	readonly enabled?: boolean;
	readonly prompt?: string;
	/** True when the instructions differ from the default ones. */
	readonly customized?: boolean;
	/** Sent back with every change; a change without it is refused. */
	readonly revisionId?: string;
}

export interface ICloudProjectSystemAgents {
	readonly agents: readonly ICloudProjectSystemAgent[];
	readonly maxPromptBytes?: number;
}

/** A service that a person can connect their account to. */
export interface ICloudProjectConnector {
	readonly name: string;
	readonly displayName?: string;
	readonly description?: string;
	/** Undefined when the service did not say; it is never assumed. */
	readonly connected?: boolean;
	/** The service's own status text, shown as it is. */
	readonly status?: string;
}

export interface ICloudProjectConnectorChange {
	/** Where the person must grant consent, as the service sent it; use `getCloudProjectsConsentUrl` before opening it. */
	readonly consentUrl?: string;
}

function asRecord(value: unknown): Record<string, unknown> | undefined {
	return typeof value === 'object' && value !== null && !Array.isArray(value) ? value as Record<string, unknown> : undefined;
}

function asString(value: unknown, maxLength = 100_000): string | undefined {
	return typeof value === 'string' && value.length <= maxLength ? value : undefined;
}

function asBool(value: unknown): boolean | undefined {
	return typeof value === 'boolean' ? value : undefined;
}

function asList(value: unknown, key: string): unknown[] {
	const record = asRecord(value);
	const list = Array.isArray(value) ? value : record && Array.isArray(record[key]) ? record[key] as unknown[] : [];
	return list;
}

/** Reads the built-in agents leniently. Assumed names: `agents`, `role`, `name`/`displayName`, `description`, `enabled`, `prompt`/`instructions`, `customized`, `revisionId`/`etag`. */
export function parseCloudProjectSystemAgents(value: unknown): ICloudProjectSystemAgents {
	const agents: ICloudProjectSystemAgent[] = [];
	for (const item of asList(value, 'agents')) {
		const record = asRecord(item);
		const role = asString(record?.role, 200);
		if (!record || !role) {
			continue;
		}
		agents.push({
			role,
			name: asString(record.displayName, 500) ?? asString(record.name, 500),
			description: asString(record.description, 5000),
			enabled: asBool(record.enabled),
			prompt: asString(record.prompt) ?? asString(record.instructions),
			customized: asBool(record.customized),
			revisionId: asString(record.revisionId, 500) ?? asString(record.etag, 500),
		});
	}
	return { agents, maxPromptBytes: typeof asRecord(value)?.maxPromptBytes === 'number' ? asRecord(value)?.maxPromptBytes as number : undefined };
}

/** The service reports `status` and no `connected` flag; only statuses that are known to mean one or the other decide it. */
function getConnectedFromStatus(status: string | undefined): boolean | undefined {
	switch (status?.trim().toLowerCase().replace(/[\s-]+/g, '_')) {
		case 'connected':
			return true;
		case 'not_connected':
		case 'disconnected':
			return false;
		default:
			return undefined;
	}
}

/** Reads the connectors leniently. Assumed names: `connectors`, `name`, `displayName`/`title`, `description`, `connected`, `status`. */
export function parseCloudProjectConnectors(value: unknown): readonly ICloudProjectConnector[] {
	const connectors: ICloudProjectConnector[] = [];
	for (const item of asList(value, 'connectors')) {
		const record = asRecord(item);
		const name = asString(record?.name, 200);
		if (!record || !name) {
			continue;
		}
		connectors.push({
			name,
			displayName: asString(record.displayName, 500) ?? asString(record.title, 500),
			description: asString(record.description, 5000),
			connected: asBool(record.connected) ?? getConnectedFromStatus(asString(record.status, 200)),
			status: asString(record.status, 200),
		});
	}
	return connectors;
}

/** Reads the answer to a connect request. Assumed name: `consentUrl`. */
export function parseCloudProjectConnectorChange(value: unknown): ICloudProjectConnectorChange {
	return { consentUrl: asString(asRecord(value)?.consentUrl, 4000) };
}

/** Returns the address to send the person to for consent, or `undefined` unless it is an https address. */
export function getCloudProjectsConsentUrl(value: string | undefined): string | undefined {
	if (!value) {
		return undefined;
	}
	try {
		const url = new URL(value);
		return url.protocol === 'https:' && !url.username && !url.password ? url.toString() : undefined;
	} catch {
		return undefined;
	}
}

/** Whether the service refused because the change needs the person's own sign-in rather than the token this client has. */
export function isCloudProjectsPersonTokenRequired(error: unknown): boolean {
	return error instanceof CloudProjectsApiError && error.status === 403 && error.code === 'person_token_required';
}
