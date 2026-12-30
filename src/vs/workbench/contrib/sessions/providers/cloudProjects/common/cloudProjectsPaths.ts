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
	workers: (projectId: string) => `projects/${segment(projectId)}/workers`,
	sessions: (view: 'active' | 'archived', page: ICloudProjectsPageParams = {}) => withQuery('sessions', { view, ...page }),
	sessionCommands: (sessionId: string) => `sessions/${segment(sessionId)}/commands`,
	sessionRename: (sessionId: string) => `sessions/${segment(sessionId)}/rename`,
	sessionArchive: (sessionId: string) => `sessions/${segment(sessionId)}/archive`,
	sessionClose: (sessionId: string) => `sessions/${segment(sessionId)}/close`,

	// Inbox
	inbox: (page: ICloudProjectsPageParams = {}) => withQuery('inbox', { ...page }),
	projectInbox: (projectId: string, state: 'open' | 'resolved' | 'snoozed' | undefined, page: ICloudProjectsPageParams = {}) =>
		withQuery(`inbox/projects/${segment(projectId)}`, { state, ...page }),
	inboxItem: (itemId: string) => `inbox/${segment(itemId)}`,
	inboxResponse: (itemId: string) => `inbox/${segment(itemId)}/response`,
	inboxReply: (itemId: string) => `inbox/${segment(itemId)}/reply`,
	inboxSnooze: (itemId: string) => `inbox/${segment(itemId)}/snooze`,

	// Overview and library
	activity: (projectId: string, page: ICloudProjectsPageParams = {}) => withQuery(`projects/${segment(projectId)}/activity`, { ...page }),
	outputs: (projectId: string, page: ICloudProjectsPageParams = {}) => withQuery(`projects/${segment(projectId)}/outputs`, { ...page }),

	// TODO: Verify the automation endpoints against the service; they are best-guess REST paths. Nothing in this repository
	// describes the project-scoped service. The only analogue is the repository automations API, which also uses PATCH to
	// update, DELETE on the automation to remove it and a `/tasks` collection for runs. The runs path below is used with GET
	// to list the history and with POST to start a run, as the repository API does for its tasks.
	automations: (projectId: string) => `projects/${segment(projectId)}/automations`,
	automation: (projectId: string, automationId: string) => `projects/${segment(projectId)}/automations/${segment(automationId)}`,
	automationRuns: (projectId: string, automationId: string) => `projects/${segment(projectId)}/automations/${segment(automationId)}/runs`,
	automationEnable: (projectId: string, automationId: string) => `projects/${segment(projectId)}/automations/${segment(automationId)}/enable`,
	automationDisable: (projectId: string, automationId: string) => `projects/${segment(projectId)}/automations/${segment(automationId)}/disable`,
	automationProposals: (projectId: string) => `projects/${segment(projectId)}/automation-proposals`,
	automationProposalAccept: (projectId: string, proposalId: string) => `projects/${segment(projectId)}/automation-proposals/${segment(proposalId)}/accept`,
	automationProposalDismiss: (projectId: string, proposalId: string) => `projects/${segment(projectId)}/automation-proposals/${segment(proposalId)}/dismiss`,

	// Settings
	projectSettings: (projectId: string) => `projects/${segment(projectId)}/settings`,
	workerLimit: (projectId: string) => `projects/${segment(projectId)}/worker-limit`,
	memory: (projectId: string) => `projects/${segment(projectId)}/memory`,
	stop: (projectId: string) => `projects/${segment(projectId)}/stop`,
	repositoryAutonomy: (projectId: string, repositoryId: string) => `projects/${segment(projectId)}/repositories/${segment(repositoryId)}/autonomy`,
	accountSettings: () => 'settings',

	// Account
	userGrant: () => 'user/grant',
	environments: () => 'environments',
	copilotModels: () => 'copilot-models',
} as const;
