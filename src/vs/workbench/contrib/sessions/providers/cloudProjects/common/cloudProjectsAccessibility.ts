/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';

/** Joins a name with the states that are otherwise only shown visually, skipping the ones that are empty. */
export function joinCloudProjectAriaLabel(name: string, ...states: readonly (string | undefined)[]): string {
	return [name, ...states.filter((state): state is string => !!state)].join(', ');
}

/** The spoken form of the inbox count shown as a badge, or undefined when nothing needs attention. */
export function describeCloudProjectInboxCount(count: number | undefined): string | undefined {
	if (!count || count < 0) {
		return undefined;
	}
	return count === 1 ? localize('cloudProjects.a11y.inboxCountOne', "1 item needs attention") : localize('cloudProjects.a11y.inboxCountMany', "{0} items need attention", count);
}

/** The spoken form of a row's inline action, so that it is known that Enter runs it. */
export function describeCloudProjectRowAction(label: string | undefined): string | undefined {
	return label ? localize('cloudProjects.a11y.rowAction', "press Enter to {0}", label.toLowerCase()) : undefined;
}
