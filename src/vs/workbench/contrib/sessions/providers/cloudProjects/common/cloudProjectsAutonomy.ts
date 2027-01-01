/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { CloudProjectAutonomy } from './cloudProjectsManagement.js';

export interface ICloudProjectAutonomyOption {
	readonly value: string;
	readonly label: string;
}

/** The autonomy levels from the least to the most autonomous. */
export function getCloudProjectAutonomyOptions(): readonly ICloudProjectAutonomyOption[] {
	return [
		{ value: CloudProjectAutonomy.L1, label: localize('cloudProjects.autonomy.l1', "Suggest") },
		{ value: CloudProjectAutonomy.L2, label: localize('cloudProjects.autonomy.l2', "Draft") },
		{ value: CloudProjectAutonomy.L3, label: localize('cloudProjects.autonomy.l3', "Supervised") },
		{ value: CloudProjectAutonomy.L4, label: localize('cloudProjects.autonomy.l4', "Autonomous") },
		{ value: CloudProjectAutonomy.L5, label: localize('cloudProjects.autonomy.l5', "Full") },
	];
}

/** The level a new project starts with: the one where sessions only suggest. */
export function getCloudProjectDefaultAutonomy(): string {
	return CloudProjectAutonomy.L1;
}

/** Names a level. A value the service adds later is shown as it is. */
export function getCloudProjectAutonomyLabel(value: string): string {
	return getCloudProjectAutonomyOptions().find(option => option.value === value)?.label ?? value;
}

/** How far sessions may change automations, from the least to the most. */
export function getCloudProjectFactoryAutonomyOptions(): readonly ICloudProjectAutonomyOption[] {
	return [
		{ value: 'propose', label: localize('cloudProjects.factory.propose', "Propose") },
		{ value: 'tune', label: localize('cloudProjects.factory.tune', "Tune") },
		{ value: 'self_manage', label: localize('cloudProjects.factory.selfManage', "Self-manage") },
	];
}

export function getCloudProjectFactoryAutonomyLabel(value: string): string {
	return getCloudProjectFactoryAutonomyOptions().find(option => option.value === value)?.label ?? value;
}

export function getCloudProjectFactoryAutonomyDescription(value: string): string | undefined {
	switch (value) {
		case 'propose': return localize('cloudProjects.factory.propose.description', "Sessions propose automation changes for your approval.");
		case 'tune': return localize('cloudProjects.factory.tune.description', "Sessions edit existing automations on their own and propose new ones for your approval.");
		case 'self_manage': return localize('cloudProjects.factory.selfManage.description', "Sessions create and change automations on their own.");
		default: return undefined;
	}
}

/** The automation-change value that goes with a level: levels 1 to 4 propose, level 5 manages itself. */
export function getCloudProjectPairedFactoryAutonomy(level: string): string | undefined {
	switch (level) {
		case CloudProjectAutonomy.L1:
		case CloudProjectAutonomy.L2:
		case CloudProjectAutonomy.L3:
		case CloudProjectAutonomy.L4:
			return 'propose';
		case CloudProjectAutonomy.L5:
			return 'self_manage';
		default:
			return undefined;
	}
}

/** True when the automation-change value is not the one that goes with the level, so no level describes the pair. */
export function isCustomCloudProjectAutonomy(level: string | undefined, factory: string | undefined): boolean {
	return level !== undefined && factory !== undefined && getCloudProjectPairedFactoryAutonomy(level) !== factory;
}

/** Says in words what a level and automation-change pair that no level describes allows. */
export function describeCustomCloudProjectAutonomy(level: string, factory: string): string {
	return localize('cloudProjects.autonomy.custom', "Custom: {0} level, {1} for automation changes", getCloudProjectAutonomyLabel(level), getCloudProjectFactoryAutonomyLabel(factory));
}

export interface ICloudProjectResponsibility {
	readonly label: string;
	readonly value: string;
}

/** Who does what at a level. The automations row is left out when a separate setting shows it. */
export function getCloudProjectResponsibilities(level: string | undefined, factory: string | undefined, includeAutomations: boolean): readonly ICloudProjectResponsibility[] {
	const index = getCloudProjectAutonomyOptions().findIndex(option => option.value === level);
	if (index < 0) {
		return [];
	}
	const rows: ICloudProjectResponsibility[] = [
		{ label: localize('cloudProjects.responsibility.merge', "Merge pull requests"), value: index < 2 ? localize('cloudProjects.responsibility.you.merge', "You merge") : localize('cloudProjects.responsibility.sessions.merge', "Sessions merge") },
		{ label: localize('cloudProjects.responsibility.answer', "Answer sessions' questions"), value: index < 3 ? localize('cloudProjects.responsibility.you.answer', "You answer") : localize('cloudProjects.responsibility.sessions.answer', "Sessions answer") },
	];
	if (includeAutomations) {
		const label = localize('cloudProjects.responsibility.automations', "Change automations");
		const approval = localize('cloudProjects.responsibility.approval', "Your approval");
		const sessions = localize('cloudProjects.responsibility.sessions.change', "Sessions change");
		switch (factory) {
			case 'propose': rows.push({ label, value: approval }); break;
			case 'tune': rows.push({ label, value: localize('cloudProjects.responsibility.tune', "Edit existing, propose new") }); break;
			case 'self_manage': rows.push({ label, value: sessions }); break;
			default: rows.push({ label, value: index >= 3 ? sessions : approval });
		}
	}
	return rows;
}

/** Whether a repository may use this level: never a higher one than the project's. */
export function isCloudProjectAutonomyAllowedFor(level: string, projectLevel: string | undefined): boolean {
	const options = getCloudProjectAutonomyOptions();
	const index = options.findIndex(option => option.value === level);
	const limit = options.findIndex(option => option.value === projectLevel);
	return index >= 0 && (limit < 0 || index <= limit);
}

/** Whether a level is higher than another. A level that is not known, or a missing one, is never higher. */
export function isCloudProjectAutonomyRaised(baseline: string | undefined, current: string | undefined): boolean {
	const options = getCloudProjectAutonomyOptions();
	const from = options.findIndex(option => option.value === baseline);
	const to = options.findIndex(option => option.value === current);
	return from >= 0 && to > from;
}

/**
 * Tells whether the project's effective level has risen since an agent was refused for lack of it. The level
 * first read while a refusal is the latest event is the one it was refused at; a failed read changes nothing but
 * keeps the notice, since it can't be shown that the level rose.
 */
export class CloudProjectsRefusalAutonomy {

	private _refusal: string | undefined;
	private _baseline: string | undefined;
	private _raised = false;

	get raised(): boolean {
		return this._raised;
	}

	/** @param refusal Identifies the refusal being shown, or `undefined` when there is none. @param level The effective level just read, or `undefined` when the read failed. */
	observe(refusal: string | undefined, level: string | undefined): void {
		if (refusal !== this._refusal) {
			this._refusal = refusal;
			this._baseline = undefined;
			this._raised = false;
		}
		if (!refusal) {
			return;
		}
		if (level === undefined) {
			this._raised = false;
			return;
		}
		this._baseline ??= level;
		this._raised = isCloudProjectAutonomyRaised(this._baseline, level);
	}
}
