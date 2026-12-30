/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

/** Content loading progress or recovery scoped to recorded history or live interaction. */
export interface IChatSessionHistoryStatus {
	readonly kind: 'history' | 'live';
	readonly isLoading?: boolean;
	/** Shows the status in a chat that can be written to, and while its host connection is quiet, instead of only in a read-only chat. */
	readonly alwaysShown?: boolean;
	readonly message: string;
	readonly action?: { readonly label: string; readonly run: () => Promise<void> };
}
