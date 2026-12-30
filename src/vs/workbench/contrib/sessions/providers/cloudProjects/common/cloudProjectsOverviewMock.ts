/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { ICloudProjectsPage } from './cloudProjectsDataModels.js';
import { ICloudProjectOverviewProvider, ICloudProjectReceiptsOptions } from './cloudProjectsOverviewClient.js';
import {
	createCloudProjectArtifactContent,
	ICloudProjectArtifact,
	ICloudProjectArtifactContent,
	ICloudProjectCapacity,
	ICloudProjectDigest,
	ICloudProjectReceipt,
	ICloudProjectState,
} from './cloudProjectsOverviewTypes.js';
import { ICloudProjectsPageParams } from './cloudProjectsPaths.js';

const receipts: readonly ICloudProjectReceipt[] = [
	{ id: 'receipt-1', kind: 'worker', text: 'A review worker started.', sessionId: 'session-review', createdAt: '2025-01-18T16:22:00Z', links: [] },
	{
		id: 'receipt-2', kind: 'pullRequest', text: 'The test worker opened a pull request.', sessionId: 'session-tests', createdAt: '2025-01-18T16:24:00Z',
		links: [{ kind: 'pullRequest', url: 'https://github.com/octo/aster-editor/pull/42', title: 'Improve keyboard navigation', number: 42, repository: 'octo/aster-editor' }],
	},
	{
		id: 'receipt-3', kind: 'issue', text: 'A related issue was linked.', createdAt: '2025-01-18T16:25:00Z',
		links: [{ kind: 'issue', url: 'https://github.com/octo/aster-editor/issues/7', title: 'Focus is lost after closing the panel', number: 7, repository: 'octo/aster-editor' }],
	},
];

const artifactFiles: ReadonlyArray<ICloudProjectArtifact & { readonly body: string }> = [
	{ tag: 'review', name: 'accessibility-report.md', contentType: 'text/markdown', createdAt: '2025-01-18T16:28:00Z', sessionId: 'session-review', body: '# Accessibility report\n\nAll panels are reachable by keyboard.\n' },
	{ tag: 'review', name: 'notes.html', contentType: 'text/html', createdAt: '2025-01-18T16:29:00Z', body: '<h1>Notes</h1><script>alert(1)</script>' },
	{ tag: 'review', name: 'diagram.svg', contentType: 'image/svg+xml', createdAt: '2025-01-18T16:30:00Z', body: '<svg xmlns="http://www.w3.org/2000/svg"></svg>' },
];

/** Deterministic sample data for developing and testing the Overview and Library without the service. */
export class CloudProjectOverviewMock implements ICloudProjectOverviewProvider {

	async getState(): Promise<ICloudProjectState> {
		return { status: 'active', stopped: false, coordinatorStarted: true };
	}

	async getCapacity(): Promise<ICloudProjectCapacity> {
		return { running: 2, limit: 3, atCapacity: false };
	}

	async getDigest(): Promise<ICloudProjectDigest> {
		return { summary: 'One pull request opened since you last looked.', items: receipts.slice(1, 2) };
	}

	async listReceipts(_projectId: string, options: ICloudProjectReceiptsOptions = {}): Promise<ICloudProjectsPage<ICloudProjectReceipt>> {
		const start = options.cursor ? Number(options.cursor) : 0;
		const end = start + (options.limit ?? receipts.length);
		return { items: receipts.slice(start, end), nextCursor: end < receipts.length ? String(end) : undefined };
	}

	async getNeedsYouCount(): Promise<number> {
		return 2;
	}

	async markLooked(): Promise<void> { }

	async listArtifacts(_projectId: string, page: ICloudProjectsPageParams = {}): Promise<ICloudProjectsPage<ICloudProjectArtifact>> {
		const start = page.cursor ? Number(page.cursor) : 0;
		const end = start + (page.limit ?? artifactFiles.length);
		return { items: artifactFiles.slice(start, end).map(({ body, ...artifact }) => ({ ...artifact, bytes: body.length })), nextCursor: end < artifactFiles.length ? String(end) : undefined };
	}

	async downloadArtifact(artifact: Pick<ICloudProjectArtifact, 'tag' | 'name'>): Promise<ICloudProjectArtifactContent> {
		const file = artifactFiles.find(candidate => candidate.tag === artifact.tag && candidate.name === artifact.name);
		if (!file) {
			throw new CloudProjectsApiError('The artifact was not found.', 'not_found', 404, false);
		}
		return createCloudProjectArtifactContent(new TextEncoder().encode(file.body), file.contentType);
	}
}
