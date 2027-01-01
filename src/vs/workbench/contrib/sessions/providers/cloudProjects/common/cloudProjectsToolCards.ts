/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { ICloudProjectToolCall } from './cloudProjects.js';

/*
 * Some of the coordinator's tool calls mean more to the person than a generic tool row. The tool names and
 * result shapes come from the service's existing clients and are read leniently: anything that doesn't fit
 * stays an ordinary row. Tool input and output are untrusted and are never executed.
 */

export const CLOUD_PROJECTS_MAX_KIT_LANES = 32;

export interface ICloudProjectsKitLane {
	readonly name: string;
	readonly title: string;
	readonly proposalId: string;
}

export type CloudProjectsToolCard =
	| { readonly kind: 'ordinary' }
	| { readonly kind: 'hidden' }
	| { readonly kind: 'kit'; readonly kitName: string; readonly lanes: readonly ICloudProjectsKitLane[] }
	| { readonly kind: 'memoryUpdated' }
	| { readonly kind: 'messagedSession'; readonly sessionId: string }
	| { readonly kind: 'refusal'; readonly reason: CloudProjectsRefusalReason };

export type CloudProjectsRefusalReason = 'autonomy' | 'merge';

function isFinished(tool: ICloudProjectToolCall): boolean {
	const status = tool.status.toLowerCase();
	return !tool.error && (status === 'completed' || status === 'complete' || status === 'succeeded' || status === 'success' || status === 'done');
}

function parseObject(text: string | undefined): Record<string, unknown> | undefined {
	if (!text) {
		return undefined;
	}
	try {
		const value: unknown = JSON.parse(text);
		return typeof value === 'object' && value !== null && !Array.isArray(value) ? value as Record<string, unknown> : undefined;
	} catch {
		return undefined;
	}
}

function nonEmptyString(value: unknown): string | undefined {
	return typeof value === 'string' && value ? value : undefined;
}

/** The team a finished kit proposal call offers: its name and up to 32 lanes, each naming a proposal to look up. */
export function parseCloudProjectsKitProposal(output: string | undefined): { readonly kitName: string; readonly lanes: readonly ICloudProjectsKitLane[] } | undefined {
	const body = parseObject(output);
	const kitName = nonEmptyString(body?.kit);
	if (!body || !kitName || !Array.isArray(body.lanes)) {
		return undefined;
	}
	const lanes: ICloudProjectsKitLane[] = [];
	for (const entry of body.lanes as unknown[]) {
		const lane = typeof entry === 'object' && entry !== null ? entry as Record<string, unknown> : undefined;
		const proposalId = nonEmptyString(lane?.proposalId);
		if (lane && proposalId) {
			lanes.push({ name: nonEmptyString(lane.name) ?? '', title: nonEmptyString(lane.title) ?? '', proposalId });
		}
		if (lanes.length === CLOUD_PROJECTS_MAX_KIT_LANES) {
			break;
		}
	}
	return { kitName, lanes };
}

/** What a tool call should look like to the person. */
export function classifyCloudProjectsTool(tool: ICloudProjectToolCall): CloudProjectsToolCard {
	switch (tool.name) {
		case 'project_memory_get':
			return { kind: 'hidden' };
		case 'project_memory_set':
			return isFinished(tool) ? { kind: 'memoryUpdated' } : { kind: 'ordinary' };
		case 'factory_kit_propose': {
			const kit = isFinished(tool) ? parseCloudProjectsKitProposal(tool.output) : undefined;
			return kit?.lanes.length ? { kind: 'kit', ...kit } : { kind: 'ordinary' };
		}
		case 'send_message': {
			const body = parseObject(tool.output);
			const sessionId = nonEmptyString(body?.sessionId);
			return body?.status === 'delivered' && sessionId ? { kind: 'messagedSession', sessionId } : { kind: 'ordinary' };
		}
	}
	const refusal = parseCloudProjectsRefusal(tool);
	return refusal ? { kind: 'refusal', reason: refusal } : { kind: 'ordinary' };
}

/** A refusal that asks for more autonomy, whichever tool reported it. */
export function parseCloudProjectsRefusal(tool: ICloudProjectToolCall): CloudProjectsRefusalReason | undefined {
	const code = nonEmptyString(parseObject(tool.output)?.error) ?? nonEmptyString(parseObject(tool.output)?.code) ?? tool.error ?? '';
	if (code.includes('settings_raise_requires_person')) {
		return 'autonomy';
	}
	return code.includes('merge_requires_approval') ? 'merge' : undefined;
}
