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

function createOutputs(ago: (minutes: number) => string): readonly ICloudProjectOutput[] {
	return [
		{ id: 'output-1', kind: 'worker', text: 'A review worker started.', sessionId: 'session-review', createdAt: ago(50), links: [] },
		{
			id: 'output-2', kind: 'pullRequest', text: 'The test worker opened a pull request.', sessionId: 'session-tests', createdAt: ago(40),
			links: [{ kind: 'pullRequest', url: 'https://github.com/octo/aster-editor/pull/42', title: 'Improve keyboard navigation', number: 42, repository: 'octo/aster-editor' }],
		},
		{
			id: 'output-3', kind: 'issue', text: 'A related issue was linked.', createdAt: ago(30),
			links: [{ kind: 'issue', url: 'https://github.com/octo/aster-editor/issues/7', title: 'Focus is lost after closing the panel', number: 7, repository: 'octo/aster-editor' }],
		},
	];
}

function createArtifactFiles(ago: (minutes: number) => string): ReadonlyArray<ICloudProjectArtifact & { readonly body: string }> {
	return [
		{ tag: 'review', state: 'saved' as const, name: 'accessibility-report.md', createdAt: ago(30), sessionId: 'session-review', body: '# Accessibility report\n\nAll panels are reachable by keyboard.\n' },
		{ tag: 'review', state: 'saved' as const, name: 'notes.html', createdAt: ago(25), body: '<h1>Notes</h1><script>alert(1)</script>' },
		{ tag: 'review', state: 'saved' as const, name: 'diagram.svg', createdAt: ago(20), body: '<svg xmlns="http://www.w3.org/2000/svg"></svg>' },
		{ tag: 'review', state: 'missing' as const, name: 'recording.bin', reason: 'too_large', maxBytes: 8 * 1024 * 1024, createdAt: ago(15), body: '' },
	];
}

/** Deterministic sample data for developing and testing the Overview and Library without the service. */
export class CloudProjectOverviewMock implements ICloudProjectOverviewProvider {

	private readonly _ago: (minutes: number) => string;
	private readonly _outputs: readonly ICloudProjectOutput[];
	private readonly _artifactFiles: ReadonlyArray<ICloudProjectArtifact & { readonly body: string }>;

	/** The sample times are relative to `now`, which tests replace to stay deterministic. */
	constructor(now: () => number = Date.now) {
		// The times are fixed when the mock is made, so reading twice gives the same data.
		const start = now();
		this._ago = minutes => new Date(start - minutes * 60_000).toISOString();
		const ago = this._ago;
		this._outputs = createOutputs(ago);
		this._artifactFiles = createArtifactFiles(ago);
	}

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
				{ sessionId: 'session-review', title: 'Review accessibility', status: 'working', repositoryFullName: 'octo/aster-editor', step: { label: 'Reading panels', done: 2, total: 5 }, linkedItems: [], lastActivityAt: this._ago(50), archived: false },
				{ sessionId: 'session-tests', title: 'Add keyboard tests', status: 'needs_answer', repositoryFullName: 'octo/aster-editor', item: { kind: 'pullRequest', number: '42', title: 'Improve keyboard navigation' }, linkedItems: [{ url: 'https://github.com/octo/aster-editor/pull/42' }], lastActivityAt: this._ago(40), archived: false },
				{ sessionId: 'session-docs', title: 'Update the docs', status: 'completed', linkedItems: [], lastActivityAt: this._ago(120), archived: false },
			],
		};
	}

	async getOutputCounts(): Promise<ICloudProjectOutputCounts> {
		return { total: 2, byKindAction: [{ kind: 'pullRequest', action: 'opened', outputs: 1 }], buckets: [], partial: false };
	}

	async listOutputs(_projectId: string, page: ICloudProjectsPageParams = {}): Promise<ICloudProjectOutputsPage> {
		const start = page.cursor ? Number(page.cursor) : 0;
		const end = start + (page.limit ?? this._outputs.length);
		return { items: this._outputs.slice(start, end), nextCursor: end < this._outputs.length ? String(end) : undefined, partial: false };
	}

	async getNeedsYouCount(): Promise<number> {
		return 2;
	}

	async markLooked(): Promise<void> { }

	async listArtifacts(_projectId: string, page: ICloudProjectsPageParams = {}): Promise<ICloudProjectsPage<ICloudProjectArtifact>> {
		const start = page.cursor ? Number(page.cursor) : 0;
		const end = start + (page.limit ?? this._artifactFiles.length);
		return { items: this._artifactFiles.slice(start, end).map(({ body, ...artifact }) => ({ ...artifact, size: artifact.state === 'missing' ? 16 * 1024 * 1024 : body.length })), nextCursor: end < this._artifactFiles.length ? String(end) : undefined };
	}

	async downloadArtifact(artifact: Pick<ICloudProjectArtifact, 'tag' | 'name'>): Promise<ICloudProjectArtifactContent> {
		const file = this._artifactFiles.find(candidate => candidate.tag === artifact.tag && candidate.name === artifact.name);
		if (!file) {
			throw new CloudProjectsApiError('The artifact was not found.', 'not_found', 404, false);
		}
		return createCloudProjectArtifactContent(new TextEncoder().encode(file.body), undefined, file.name);
	}
}
