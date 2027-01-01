/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { groupBy } from '../../../../../../base/common/collections.js';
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
	parseCloudProjectArtifactPage,
	parseCloudProjectOutput,
} from './cloudProjectsOverviewTypes.js';
import { ICloudProjectsPageParams } from './cloudProjectsPaths.js';
import { ICloudProjectPullRequestDetails, ICloudProjectPullRequestReader } from './cloudProjectsPullRequestStates.js';

/** The sample records use the field names the service sends, and go through the same parsers. */
function createOutputs(ago: (minutes: number) => string): readonly ICloudProjectOutput[] {
	return [
		{ outputId: 'output-1', kind: 'worker', action: 'started', reportedBySessionId: 'session-review', repositoryId: '981234', reportedAt: ago(50) },
		{ outputId: 'output-2', kind: 'pullRequest', action: 'opened', title: 'Improve keyboard navigation', url: 'https://github.com/octo/aster-editor/pull/42', reportedBySessionId: 'session-tests', repositoryId: '981234', reportedAt: ago(40) },
		{ outputId: 'output-3', kind: 'issue', action: 'created', title: 'Focus is lost after closing the panel', url: 'https://github.com/octo/aster-editor/issues/7', repositoryId: '981234', reportedAt: ago(30) },
		{ outputId: 'output-4', kind: 'artifact', action: 'created', artifact: { tag: 'review', name: 'accessibility-report.md' }, reportedBySessionId: 'session-review', repositoryId: '981235', reportedAt: ago(25) },
		// The service does not always send a title, and does not always report that a pull request was merged.
		{ outputId: 'output-5', kind: 'pullRequest', action: 'opened', url: 'https://github.com/octo/aster-editor/pull/43', repositoryId: '981234', reportedAt: ago(90) },
		{ outputId: 'output-6', kind: 'pullRequest', action: 'opened', url: 'https://github.com/octo/aster-editor/pull/38', repositoryId: '981234', reportedAt: ago(180) },
		{ outputId: 'output-7', kind: 'pullRequest', action: 'opened', url: 'https://github.com/octo/aster-docs/pull/5', repositoryId: '981235', reportedAt: ago(200) },
	].flatMap(record => parseCloudProjectOutput(record) ?? []);
}

function createArtifactFiles(ago: (minutes: number) => string): ReadonlyArray<ICloudProjectArtifact & { readonly body: string }> {
	const files = [
		{ name: 'accessibility-report.md', reportedBySessionId: 'session-review', reportedAt: ago(30), body: '# Accessibility report\n\nAll panels are reachable by keyboard.\n' },
		{ name: 'notes.html', createdAt: ago(25), body: '<h1>Notes</h1><script>alert(1)</script>' },
		{ name: 'diagram.svg', createdAt: ago(20), body: '<svg xmlns="http://www.w3.org/2000/svg"></svg>' },
	];
	const parsed = parseCloudProjectArtifactPage({ tag: 'review', artifacts: files.filter(file => file.createdAt).map(({ body, ...file }) => file), reported: files.filter(file => file.reportedAt).map(({ body, ...file }) => ({ ...file, tag: 'review' })), missing: [{ name: 'recording.bin', reason: 'too_large', maxBytes: 8 * 1024 * 1024, createdAt: ago(15) }] }).items;
	const order = (artifact: ICloudProjectArtifact) => files.findIndex(file => file.name === artifact.name);
	return parsed.map(artifact => ({ ...artifact, body: files.find(file => file.name === artifact.name)?.body ?? '' })).sort((a, b) => (order(a) < 0 ? files.length : order(a)) - (order(b) < 0 ? files.length : order(b)));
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
				// A worker without a name is reported under its repository.
				{ sessionId: 'session-unnamed', title: 'aster-docs', status: 'idle', repositoryFullName: 'octo/aster-docs', linkedItems: [], lastActivityAt: this._ago(180), archived: false },
			],
		};
	}

	async getOutputCounts(): Promise<ICloudProjectOutputCounts> {
		// Counted from the sample outputs, which are all recent, so the numbers agree with the list.
		const counted = groupBy(this._outputs, ({ kind, action }) => `${kind}:${action}`);
		return { total: this._outputs.length, byKindAction: Object.values(counted).map(outputs => ({ kind: outputs![0].kind, action: outputs![0].action ?? 'unknown', outputs: outputs!.length })), buckets: [], partial: false };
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

const samplePullRequests: Readonly<Record<string, ICloudProjectPullRequestDetails>> = {
	'octo/aster-editor#42': { state: 'open', title: 'Improve keyboard navigation' },
	'octo/aster-editor#43': { state: 'open', title: 'Keep focus after closing the panel', isDraft: true },
	'octo/aster-editor#38': { state: 'merged', title: 'Name the toolbar buttons' },
};

/** What GitHub would say about the sample pull requests. Those not listed can't be read. */
export class CloudProjectPullRequestMockReader implements ICloudProjectPullRequestReader {
	async read(owner: string, repository: string, number: number): Promise<ICloudProjectPullRequestDetails> {
		const details = samplePullRequests[`${owner}/${repository}#${number}`];
		if (!details) {
			throw new Error('The pull request was not found.');
		}
		return details;
	}
}
