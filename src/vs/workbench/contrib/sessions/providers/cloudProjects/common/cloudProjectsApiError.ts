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
	) {
		super(message);
		this.name = 'CloudProjectsApiError';
	}
}
