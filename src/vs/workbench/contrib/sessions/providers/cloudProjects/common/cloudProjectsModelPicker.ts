/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../../nls.js';
import { canChangeCloudProjectsModel, ICloudProjectModelConfig, ICloudProjectModelSelection, isCloudProjectModelPickable } from './cloudProjectsChat.js';

export const CLOUD_PROJECTS_MODEL_OPTION_GROUP_ID = 'model';
export const CLOUD_PROJECTS_EFFORT_OPTION_GROUP_ID = 'reasoningEffort';

export interface ICloudProjectPickerItem {
	readonly id: string;
	readonly name: string;
	readonly description?: string;
	readonly locked?: boolean;
}

export interface ICloudProjectPickerGroup {
	readonly id: string;
	readonly name: string;
	readonly description: string;
	readonly items: readonly ICloudProjectPickerItem[];
}

export interface ICloudProjectModelPicker {
	readonly groups: readonly ICloudProjectPickerGroup[];
	/** The value each group currently shows, which is what the service reported, never a guess. */
	readonly values: ReadonlyMap<string, string>;
	/** Why the choices can't be changed right now, if they can't. */
	readonly disabledReason?: string;
}

export interface ICloudProjectModelPickerInput {
	readonly selection: ICloudProjectModelSelection | undefined;
	readonly config: ICloudProjectModelConfig | undefined;
	readonly sessionStatus: string | undefined;
	readonly writable: boolean;
	/** Whether the conversation is a worker's, which changes the wording only. */
	readonly isWorker?: boolean;
}

/** Why the model can't be changed now, or undefined when it can. */
export function getCloudProjectModelChangeBlock(input: Pick<ICloudProjectModelPickerInput, 'selection' | 'sessionStatus' | 'writable' | 'isWorker'>): string | undefined {
	if (!input.writable) {
		return localize('cloudProjects.modelPicker.readOnly', "You can't change the model for this project.");
	}
	if (input.selection?.unavailableReason) {
		return input.selection.unavailableReason;
	}
	if (!canChangeCloudProjectsModel(input.sessionStatus)) {
		return input.isWorker
			? localize('cloudProjects.modelPicker.notNow.worker', "The model can only be changed while the worker is ready, idle or running.")
			: localize('cloudProjects.modelPicker.notNow', "The model can only be changed while the coordinator is ready, idle or running.");
	}
	return undefined;
}

/**
 * Describes the model and reasoning effort pickers for a coordinator conversation. Only models the service
 * allows are listed; the current one is always shown, even when it can no longer be chosen. Returns
 * undefined when the service reported no models, so the conversation can still be used without a picker.
 */
export function buildCloudProjectModelPicker(input: ICloudProjectModelPickerInput): ICloudProjectModelPicker | undefined {
	const { selection, config } = input;
	if (!selection || (!selection.current && !selection.choices.length)) {
		return undefined;
	}
	const disabledReason = getCloudProjectModelChangeBlock(input);
	const currentId = selection.current?.id;
	const items: ICloudProjectPickerItem[] = selection.choices
		.filter(choice => choice.id === currentId || isCloudProjectModelPickable(choice))
		.map(choice => ({ id: choice.id, name: choice.name, locked: !!disabledReason || !isCloudProjectModelPickable(choice) }));
	if (selection.current && !items.some(item => item.id === currentId)) {
		items.unshift({ id: selection.current.id, name: selection.current.name, locked: true });
	}
	const values = new Map<string, string>();
	if (currentId) {
		values.set(CLOUD_PROJECTS_MODEL_OPTION_GROUP_ID, currentId);
	}
	const groups: ICloudProjectPickerGroup[] = [{
		id: CLOUD_PROJECTS_MODEL_OPTION_GROUP_ID,
		name: localize('cloudProjects.chat.model', "Model"),
		description: disabledReason ?? (input.isWorker
			? localize('cloudProjects.chat.model.description.worker', "The model the worker uses for its next turns.")
			: localize('cloudProjects.chat.model.description', "The model the coordinator uses for its next turns.")),
		items,
	}];
	const effort = currentId ? config?.options.find(option => option.modelIds.includes(currentId))?.reasoningEffort : undefined;
	if (effort) {
		const current = config?.current.reasoningEffort ?? effort.default;
		const effortItems = effort.values.map(value => ({ id: value, name: effort.labels[value] ?? value, locked: !!disabledReason }));
		if (current && !effortItems.some(item => item.id === current)) {
			effortItems.unshift({ id: current, name: effort.labels[current] ?? current, locked: true });
		}
		if (current) {
			values.set(CLOUD_PROJECTS_EFFORT_OPTION_GROUP_ID, current);
		}
		groups.push({
			id: CLOUD_PROJECTS_EFFORT_OPTION_GROUP_ID,
			name: localize('cloudProjects.chat.effort', "Reasoning Effort"),
			description: disabledReason ?? localize('cloudProjects.chat.effort.description', "How much the model reasons before it answers."),
			items: effortItems,
		});
	}
	return { groups, values, disabledReason };
}
