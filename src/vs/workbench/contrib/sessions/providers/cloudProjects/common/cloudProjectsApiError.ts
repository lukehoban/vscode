/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

export class CloudProjectsApiError extends Error {
	constructor(
		message: string,
		readonly code: string,
		readonly status: number | undefined,
		readonly outcomeUnknown: boolean,
		/** How long the service asked to wait before another request, from `Retry-After`. */
		readonly retryAfterMs?: number,
		/** The parsed response body of a refusal, which can carry the current item beside the error. */
		readonly body?: unknown,
	) {
		super(message);
		this.name = 'CloudProjectsApiError';
	}
}
