/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { CancellationToken } from '../../../../../../base/common/cancellation.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { URI } from '../../../../../../base/common/uri.js';
import { GitHubRequestError } from '../../../../../../platform/github/common/githubTypes.js';
import { IInstantiationService } from '../../../../../../platform/instantiation/common/instantiation.js';
import { GitHubApiClient } from '../../../../../services/github/browser/githubApiClient.js';
import { GitHubPRFetcher } from '../../../browser/github/fetchers/githubPRFetcher.js';
import { isGitHubReferenceSupported } from '../../../browser/github/githubService.js';
import { GitHubPullRequestState } from '../../../common/github/types.js';
import { sanitizeCloudProjectsText } from '../common/cloudProjectsDataModels.js';
import { CloudProjectPullRequestRateLimitError, ICloudProjectPullRequestDetails, ICloudProjectPullRequestReader } from '../common/cloudProjectsPullRequestStates.js';

const maxTitleLength = 500;

/** Reads pull requests from github.com with the signed-in account, one request each. */
export class CloudProjectPullRequestGitHubReader extends Disposable implements ICloudProjectPullRequestReader {

	private readonly _client: GitHubApiClient;
	private readonly _fetcher: GitHubPRFetcher;

	constructor(@IInstantiationService instantiationService: IInstantiationService) {
		super();
		this._client = this._register(instantiationService.createInstance(GitHubApiClient));
		this._fetcher = new GitHubPRFetcher(this._client);
	}

	async read(owner: string, repository: string, number: number, token: CancellationToken): Promise<ICloudProjectPullRequestDetails> {
		// An enterprise account would look for the same name on its own server.
		if (!isGitHubReferenceSupported(URI.from({ scheme: 'https', authority: 'github.com' }), this._client.enterpriseHost)) {
			throw new Error('Pull requests on github.com cannot be read with the current account.');
		}
		try {
			const pullRequest = await this._fetcher.getPullRequest(owner, repository, number, token, { caller: 'cloudProjectsOverview' });
			return {
				state: pullRequest.state === GitHubPullRequestState.Merged ? 'merged' : pullRequest.state === GitHubPullRequestState.Closed ? 'closed' : 'open',
				title: sanitizeCloudProjectsText(pullRequest.title, maxTitleLength),
				isDraft: pullRequest.isDraft,
			};
		} catch (error) {
			throw error instanceof GitHubRequestError && error.kind === 'rateLimit' ? new CloudProjectPullRequestRateLimitError(error.message) : error;
		}
	}
}
