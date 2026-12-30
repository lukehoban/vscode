/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { ICloudProjectsPage } from './cloudProjectsDataModels.js';
import { ICloudProjectActivity } from './cloudProjectsActivity.js';
import { ICloudProjectOverviewProvider } from './cloudProjectsOverviewClient.js';
import {
	createCloudProjectArtifactContent,
	ICloudProjectArtifact,
	ICloudProjectArtifactContent,
	ICloudProjectCapacity,
	ICloudProjectDigest,
	ICloudProjectOutput,
	ICloudProjectOutputCounts,
	ICloudProjectOutputsPage,
	ICloudProjectState,
} from './cloudProjectsOverviewTypes.js';
import { ICloudProjectsPageParams } from './cloudProjectsPaths.js';

const outputs: readonly ICloudProjectOutput[] = [
	{ id: 'output-1', kind: 'worker', text: 'A review worker started.', sessionId: 'session-review', createdAt: '2025-01-18T16:22:00Z', links: [] },
	{
		id: 'output-2', kind: 'pullRequest', text: 'The test worker opened a pull request.', sessionId: 'session-tests', createdAt: '2025-01-18T16:24:00Z',
		links: [{ kind: 'pullRequest', url: 'https://github.com/octo/aster-editor/pull/42', title: 'Improve keyboard navigation', number: 42, repository: 'octo/aster-editor' }],
	},
	{
		id: 'output-3', kind: 'issue', text: 'A related issue was linked.', createdAt: '2025-01-18T16:25:00Z',
		links: [{ kind: 'issue', url: 'https://github.com/octo/aster-editor/issues/7', title: 'Focus is lost after closing the panel', number: 7, repository: 'octo/aster-editor' }],
	},
];

const artifactFiles: ReadonlyArray<ICloudProjectArtifact & { readonly body: string }> = [
	{ tag: 'review', state: 'saved' as const, name: 'accessibility-report.md', createdAt: '2025-01-18T16:28:00Z', sessionId: 'session-review', body: '# Accessibility report\n\nAll panels are reachable by keyboard.\n' },
	{ tag: 'review', state: 'saved' as const, name: 'notes.html', createdAt: '2025-01-18T16:29:00Z', body: '<h1>Notes</h1><script>alert(1)</script>' },
	{ tag: 'review', state: 'saved' as const, name: 'diagram.svg', createdAt: '2025-01-18T16:30:00Z', body: '<svg xmlns="http://www.w3.org/2000/svg"></svg>' },
	{ tag: 'review', state: 'missing' as const, name: 'recording.bin', reason: 'too_large', maxBytes: 8 * 1024 * 1024, createdAt: '2025-01-18T16:31:00Z', body: '' },
];

/** Deterministic sample data for developing and testing the Overview and Library without the service. */
export class CloudProjectOverviewMock implements ICloudProjectOverviewProvider {

	async getState(): Promise<ICloudProjectState> {
		return { version: '1', inProgress: 2, inProgressComplete: true, repositories: [], workers: { live: 2, working: 1, needsAnswer: 1, complete: true }, concurrentWorkers: { limit: 3, source: 'default', running: 2, complete: true, atCapacity: false } };
	}

	async getCapacity(): Promise<ICloudProjectCapacity> {
		return { concurrentWorkers: { limit: 3, running: 2, complete: true, atCapacity: false }, totals: { queued: 0, waiting: 0, blocked: 0, complete: true }, repositories: [] };
	}

	async getDigest(): Promise<ICloudProjectDigest> {
		return { fingerprint: '{"version":1}' };
	}

	async getActivity(): Promise<ICloudProjectActivity> {
		return {
			partial: false, queued: 0,
			sessions: [
				{ sessionId: 'session-review', title: 'Review accessibility', status: 'working', repositoryFullName: 'octo/aster-editor', step: { label: 'Reading panels', done: 2, total: 5 }, linkedItems: [], lastActivityAt: '2025-01-18T16:22:00Z', archived: false },
				{ sessionId: 'session-tests', title: 'Add keyboard tests', status: 'needs_answer', repositoryFullName: 'octo/aster-editor', item: { kind: 'pullRequest', number: '42', title: 'Improve keyboard navigation' }, linkedItems: [{ url: 'https://github.com/octo/aster-editor/pull/42' }], lastActivityAt: '2025-01-18T16:24:00Z', archived: false },
				{ sessionId: 'session-docs', title: 'Update the docs', status: 'completed', linkedItems: [], lastActivityAt: '2025-01-18T15:00:00Z', archived: false },
			],
		};
	}

	async getOutputCounts(): Promise<ICloudProjectOutputCounts> {
		return { total: 2, byKindAction: [{ kind: 'pullRequest', action: 'opened', outputs: 1 }], buckets: [], partial: false };
	}

	async listOutputs(_projectId: string, page: ICloudProjectsPageParams = {}): Promise<ICloudProjectOutputsPage> {
		const start = page.cursor ? Number(page.cursor) : 0;
		const end = start + (page.limit ?? outputs.length);
		return { items: outputs.slice(start, end), nextCursor: end < outputs.length ? String(end) : undefined, partial: false };
	}

	async getNeedsYouCount(): Promise<number> {
		return 2;
	}

	async markLooked(): Promise<void> { }

	async listArtifacts(_projectId: string, page: ICloudProjectsPageParams = {}): Promise<ICloudProjectsPage<ICloudProjectArtifact>> {
		const start = page.cursor ? Number(page.cursor) : 0;
		const end = start + (page.limit ?? artifactFiles.length);
		return { items: artifactFiles.slice(start, end).map(({ body, ...artifact }) => ({ ...artifact, size: artifact.state === 'missing' ? 16 * 1024 * 1024 : body.length })), nextCursor: end < artifactFiles.length ? String(end) : undefined };
	}

	async downloadArtifact(artifact: Pick<ICloudProjectArtifact, 'tag' | 'name'>): Promise<ICloudProjectArtifactContent> {
		const file = artifactFiles.find(candidate => candidate.tag === artifact.tag && candidate.name === artifact.name);
		if (!file) {
			throw new CloudProjectsApiError('The artifact was not found.', 'not_found', 404, false);
		}
		return createCloudProjectArtifactContent(new TextEncoder().encode(file.body), undefined, file.name);
	}
}
