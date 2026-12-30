/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { CloudProjectAutonomy } from './cloudProjectsManagement.js';

export interface ICloudProjectAutonomyOption {
	readonly value: string;
	readonly label: string;
	readonly description: string;
}

/** The autonomy levels from the least to the most autonomous. The wording is descriptive; the service only knows the codes. */
export function getCloudProjectAutonomyOptions(): readonly ICloudProjectAutonomyOption[] {
	return [
		{ value: CloudProjectAutonomy.L1, label: localize('cloudProjects.autonomy.l1', "Ask First"), description: localize('cloudProjects.autonomy.l1.description', "The coordinator asks before it acts.") },
		{ value: CloudProjectAutonomy.L2, label: localize('cloudProjects.autonomy.l2', "Mostly Ask"), description: localize('cloudProjects.autonomy.l2.description', "The coordinator acts alone only on the safest work and asks about the rest.") },
		{ value: CloudProjectAutonomy.L3, label: localize('cloudProjects.autonomy.l3', "Balanced"), description: localize('cloudProjects.autonomy.l3.description', "The coordinator handles routine work and asks about the rest.") },
		{ value: CloudProjectAutonomy.L4, label: localize('cloudProjects.autonomy.l4', "Mostly Independent"), description: localize('cloudProjects.autonomy.l4.description', "The coordinator acts alone and asks only about significant decisions.") },
		{ value: CloudProjectAutonomy.L5, label: localize('cloudProjects.autonomy.l5', "Fully Autonomous"), description: localize('cloudProjects.autonomy.l5.description', "The coordinator acts on its own.") },
	];
}

/** Names a level. A value the service adds later is shown as it is. */
export function getCloudProjectAutonomyLabel(value: string): string {
	return getCloudProjectAutonomyOptions().find(option => option.value === value)?.label ?? value;
}

/** How far the coordinator may change its own setup, from the least to the most. */
export function getCloudProjectFactoryAutonomyOptions(): readonly ICloudProjectAutonomyOption[] {
	return [
		{ value: 'propose', label: localize('cloudProjects.factory.propose', "Propose Changes"), description: localize('cloudProjects.factory.propose.description', "The coordinator proposes changes to its own setup and waits for approval.") },
		{ value: 'tune', label: localize('cloudProjects.factory.tune', "Tune Itself"), description: localize('cloudProjects.factory.tune.description', "The coordinator adjusts its own setup within limits.") },
		{ value: 'self_manage', label: localize('cloudProjects.factory.selfManage', "Manage Itself"), description: localize('cloudProjects.factory.selfManage.description', "The coordinator manages its own setup.") },
	];
}

export function getCloudProjectFactoryAutonomyLabel(value: string): string {
	return getCloudProjectFactoryAutonomyOptions().find(option => option.value === value)?.label ?? value;
}
