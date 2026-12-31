/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

// All Cloud Projects request paths are built here so they can be verified against the service in one place.

function segment(value: string): string {
	return encodeURIComponent(value);
}

function withQuery(path: string, params: Readonly<Record<string, string | number | undefined>>): string {
	const entries = Object.entries(params).filter((entry): entry is [string, string | number] => entry[1] !== undefined && entry[1] !== '');
	if (!entries.length) {
		return path;
	}
	return `${path}?${entries.map(([key, value]) => `${encodeURIComponent(key)}=${encodeURIComponent(String(value))}`).join('&')}`;
}

export interface ICloudProjectsPageParams {
	readonly limit?: number;
	readonly cursor?: string;
}

export const cloudProjectsPaths = {
	// Workers and sessions
	workers: (projectId: string, page: ICloudProjectsPageParams = {}) => withQuery(`projects/${segment(projectId)}/workers`, { ...page }),
	sessions: (view: 'active' | 'archived', page: ICloudProjectsPageParams = {}) => withQuery('sessions', { view, ...page }),
	session: (sessionId: string) => `sessions/${segment(sessionId)}`,
	sessionCommands: (sessionId: string) => `sessions/${segment(sessionId)}/commands`,
	sessionReconnect: (sessionId: string) => `sessions/${segment(sessionId)}/reconnect`,
	sessionReplacement: (sessionId: string) => `sessions/${segment(sessionId)}/replacement`,
	sessionRename: (sessionId: string) => `sessions/${segment(sessionId)}/rename`,
	sessionClose: (sessionId: string) => `sessions/${segment(sessionId)}/close`,
	sessionArchive: (sessionId: string) => `sessions/${segment(sessionId)}/archive`,

	// Inbox
	inbox: () => 'inbox',
	/** `limit` and `cursor` apply only to the open state. */
	projectInbox: (projectId: string, state: 'open' | 'resolved' | 'snoozed', page: ICloudProjectsPageParams = {}) =>
		withQuery(`inbox/projects/${segment(projectId)}`, { state, ...(state === 'open' ? page : {}) }),
	inboxItem: (itemId: string) => `inbox/${segment(itemId)}`,
	inboxResponse: (itemId: string) => `inbox/${segment(itemId)}/response`,
	inboxReply: (itemId: string) => `inbox/${segment(itemId)}/reply`,
	inboxSnooze: (itemId: string) => `inbox/${segment(itemId)}/snooze`,

	// Overview and library
	projectState: (projectId: string) => `projects/${segment(projectId)}/state`,
	projectCapacity: (projectId: string) => `projects/${segment(projectId)}/capacity`,
	projectDigest: (projectId: string, since?: string) => withQuery(`projects/${segment(projectId)}/digest`, { since }),
	projectOutputs: (projectId: string, params: { readonly order?: string; readonly limit?: number; readonly cursor?: string; readonly bucket?: string; readonly since?: string; readonly until?: string } = {}) =>
		withQuery(`projects/${segment(projectId)}/outputs`, { ...params }),
	projectActivity: (projectId: string, page: ICloudProjectsPageParams = {}) => withQuery(`projects/${segment(projectId)}/activity`, { ...page }),
	projectLooked: (projectId: string) => `projects/${segment(projectId)}/looked`,
	projectArtifacts: (projectId: string, page: ICloudProjectsPageParams = {}) => withQuery(`projects/${segment(projectId)}/artifacts`, { ...page }),
	/** Downloads are not scoped to a project. */
	artifact: (tag: string, name: string, etag?: string) => withQuery('artifacts', { tag, name, etag }),

	// Automations are scoped to a repository; a project lists them for each of its repositories.
	automations: (repositoryId: string, params: { readonly state?: 'live' | 'deleted'; readonly limit?: number; readonly cursor?: string } = {}) =>
		withQuery(`repositories/${segment(repositoryId)}/automations`, { ...params }),
	/** Saving (PUT) and listing (GET) share this path. */
	automationsSave: (repositoryId: string) => `repositories/${segment(repositoryId)}/automations`,
	automation: (repositoryId: string, automationId: string) => `repositories/${segment(repositoryId)}/automations/${segment(automationId)}`,
	projectSelectorsPreview: (projectId: string) => `projects/${segment(projectId)}/selectors/preview`,
	automationTriggerCatalog: () => 'automation-trigger-catalog',
	automationTriggerValidation: (repositoryId: string) => `repositories/${segment(repositoryId)}/automation-trigger-validation`,
	automationEnabled: (repositoryId: string, automationId: string) => `repositories/${segment(repositoryId)}/automations/${segment(automationId)}/enabled`,
	automationRuns: (repositoryId: string, automationId: string, params: { readonly revision?: string; readonly limit?: number; readonly cursor?: string } = {}) =>
		withQuery(`repositories/${segment(repositoryId)}/automations/${segment(automationId)}/runs`, { ...params }),
	automationUsage: (repositoryId: string, automationId: string, days: number) =>
		withQuery(`repositories/${segment(repositoryId)}/automations/${segment(automationId)}/usage`, { days: String(days) }),
	automationRevisions: (repositoryId: string, automationId: string, params: { readonly limit?: number; readonly cursor?: string } = {}) =>
		withQuery(`repositories/${segment(repositoryId)}/automations/${segment(automationId)}/revisions`, { ...params }),
	automationRevision: (repositoryId: string, automationId: string, revisionId: string) =>
		`repositories/${segment(repositoryId)}/automations/${segment(automationId)}/revisions/${segment(revisionId)}`,
	automationCredentials: (repositoryId: string, automationId: string) => `repositories/${segment(repositoryId)}/automations/${segment(automationId)}/credentials`,
	automationCredential: (repositoryId: string, automationId: string, name: string) =>
		`repositories/${segment(repositoryId)}/automations/${segment(automationId)}/credentials/${segment(name)}`,
	automationRunOutputs: (repositoryId: string, runId: string) => `repositories/${segment(repositoryId)}/automation-runs/${segment(runId)}/outputs`,
	automationRunStop: (repositoryId: string, runId: string) => `repositories/${segment(repositoryId)}/automation-runs/${segment(runId)}/stop`,
	automationProposals: (projectId: string, params: { readonly state?: 'pending' | 'applying' | 'applied'; readonly owned?: boolean; readonly limit?: number; readonly cursor?: string } = {}) =>
		withQuery(`projects/${segment(projectId)}/automation-proposals`, { ...params, owned: params.owned === undefined ? undefined : String(params.owned) }),
	automationProposal: (repositoryId: string, proposalId: string, params: { readonly cursor?: string; readonly field?: string; readonly side?: 'before' | 'after' | 'request' } = {}) =>
		withQuery(`repositories/${segment(repositoryId)}/automation-proposals/${segment(proposalId)}`, { ...params }),
	automationProposalDismiss: (repositoryId: string, proposalId: string) => `repositories/${segment(repositoryId)}/automation-proposals/${segment(proposalId)}/dismiss`,

	// Templates (starter kits)
	factoryKits: () => 'factory-kits',
	factoryKitApply: (projectId: string, kitId: string) => `projects/${segment(projectId)}/factory-kits/${segment(kitId)}/apply`,

	// Settings
	projectSettings: (projectId: string) => `projects/${segment(projectId)}/settings`,
	workerLimit: (projectId: string) => `projects/${segment(projectId)}/worker-limit`,
	memory: (projectId: string) => `projects/${segment(projectId)}/memory`,
	stop: (projectId: string) => `projects/${segment(projectId)}/stop`,
	repositoryAutonomy: (projectId: string, repositoryId: string) => `projects/${segment(projectId)}/repositories/${segment(repositoryId)}/autonomy`,
	accountSettings: () => 'settings',
	systemAgents: (projectId: string) => `projects/${segment(projectId)}/system-agents`,
	systemAgent: (projectId: string, role: string) => `projects/${segment(projectId)}/system-agents/${segment(role)}`,
	systemAgentRestore: (projectId: string, role: string) => `projects/${segment(projectId)}/system-agents/${segment(role)}/restore`,
	connectors: () => 'connectors',
	connectorConnection: (name: string) => `connectors/${segment(name)}/connection`,

	// Account
	userGrant: () => 'user/grant',
	environments: () => 'environments',
	enabledEnvironments: () => 'environments/enabled',
	copilotModels: () => 'copilot-models',
} as const;
