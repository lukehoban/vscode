/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable } from '../../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../../nls.js';
import { describeAutomationCron, validateAutomationCron } from '../../../../../../platform/agentHost/common/automationCron.js';
import { createCloudProjectsRequestId } from './cloudProjects.js';
import { CloudProjectsApiError } from './cloudProjectsApiError.js';
import { ICloudProjectsDataProvider } from './cloudProjectsDataClient.js';
import {
	CloudProjectAutomationTrigger,
	ICloudProjectAutomationChange,
	ICloudProjectAutomationDetails,
	ICloudProjectAutomationInput,
	ICloudProjectAutomationProposal,
	ICloudProjectAutomationRun,
} from './cloudProjectsDataModels.js';
import { classifyCloudProjectsError, CloudProjectErrorKind } from './cloudProjectsManagement.js';
import { CloudProjectsWriteResult, CloudProjectsWriteStatus, ICloudProjectsWriteUi, runCloudProjectsWrite } from './cloudProjectsWriteRunner.js';

export const MAX_AUTOMATION_NAME_LENGTH = 100;
export const MAX_AUTOMATION_PROMPT_LENGTH = 20_000;
/** The key under which creating an automation is tracked as in flight. */
export const CREATE_AUTOMATION_KEY = 'create';

//#region Validation and presentation helpers

/** Returns why a cron expression is not usable, or `undefined` when it is. */
export function validateCloudProjectCron(expression: string): string | undefined {
	if (!expression.trim()) {
		return localize('cloudProjects.automations.cron.empty', "Enter a cron expression, for example 0 9 * * 1.");
	}
	try {
		validateAutomationCron(expression, 'UTC');
		return undefined;
	} catch (error) {
		return error instanceof Error ? error.message : String(error);
	}
}

/** Describes a cron expression in words, or returns it unchanged when it cannot be described. */
export function describeCloudProjectCron(expression: string): string {
	try {
		return describeAutomationCron(expression);
	} catch {
		return expression;
	}
}

export interface ICloudProjectAutomationInputErrors {
	readonly name?: string;
	readonly prompt?: string;
	/** One entry per schedule trigger, in order; `undefined` for a valid expression. */
	readonly cron: readonly (string | undefined)[];
	readonly hasErrors: boolean;
}

export function validateCloudProjectAutomationInput(input: ICloudProjectAutomationInput): ICloudProjectAutomationInputErrors {
	const name = input.name.trim();
	const nameError = !name
		? localize('cloudProjects.automations.name.empty', "Enter a name for the automation.")
		: name.length > MAX_AUTOMATION_NAME_LENGTH
			? localize('cloudProjects.automations.name.tooLong', "The name can be at most {0} characters long.", MAX_AUTOMATION_NAME_LENGTH)
			: undefined;
	const prompt = input.prompt.trim();
	const promptError = !prompt
		? localize('cloudProjects.automations.prompt.empty', "Enter the instructions the automation runs with.")
		: prompt.length > MAX_AUTOMATION_PROMPT_LENGTH
			? localize('cloudProjects.automations.prompt.tooLong', "The instructions can be at most {0} characters long.", MAX_AUTOMATION_PROMPT_LENGTH)
			: undefined;
	const cron = (input.triggers ?? []).flatMap(trigger => trigger.kind === 'schedule' ? [validateCloudProjectCron(trigger.cron)] : []);
	return { name: nameError, prompt: promptError, cron, hasErrors: !!nameError || !!promptError || cron.some(error => error !== undefined) };
}

/** A short, plain description of when an automation starts. */
export function describeCloudProjectTrigger(trigger: CloudProjectAutomationTrigger): string {
	return trigger.kind === 'schedule' ? describeCloudProjectCron(trigger.cron) : trigger.event;
}

function formatTriggers(triggers: readonly CloudProjectAutomationTrigger[]): string | undefined {
	return triggers.length ? triggers.map(trigger => trigger.kind === 'schedule' ? trigger.cron : trigger.event).join(', ') : undefined;
}

/** The changes a proposal would make, from the service's own description or, when it has none, derived from the proposed values. */
export function getCloudProjectProposalChanges(proposal: ICloudProjectAutomationProposal, automations: readonly ICloudProjectAutomationDetails[]): readonly ICloudProjectAutomationChange[] {
	if (proposal.changes.length) {
		return proposal.changes;
	}
	const current = proposal.automationId ? automations.find(automation => automation.automationId === proposal.automationId) : undefined;
	if (proposal.kind === 'delete') {
		return [{ field: 'automation', before: current?.name ?? proposal.name }];
	}
	const proposed: readonly ICloudProjectAutomationChange[] = [
		{ field: 'name', before: current?.name, after: proposal.name },
		{ field: 'triggers', before: current && formatTriggers(current.triggers), after: formatTriggers(proposal.triggers) },
		{ field: 'prompt', before: current?.prompt, after: proposal.prompt },
	];
	return proposal.kind === 'update' && current
		? proposed.filter(change => change.before !== change.after)
		: proposed.filter(change => change.after !== undefined);
}

/**
 * Whether the service refused to apply a proposal because only a person may decide it. The service signals this with
 * a rejection rather than a specific code, so anything that is not a transient failure counts.
 */
function isPersonOnlyRefusal(error: unknown): boolean {
	if (!(error instanceof CloudProjectsApiError)) {
		return false;
	}
	return /person|human|manual/i.test(error.code)
		|| error.status === 403 || error.status === 409 || error.status === 422;
}

//#endregion

export type CloudProjectAutomationsState =
	| { readonly kind: 'loading' }
	| { readonly kind: 'notAuthorized' }
	| { readonly kind: 'error'; readonly message: string }
	| {
		readonly kind: 'ready';
		readonly automations: readonly ICloudProjectAutomationDetails[];
		readonly proposals: readonly ICloudProjectAutomationProposal[];
		/** Whether the proposals could not be read, which leaves the automations usable. */
		readonly proposalsUnavailable: boolean;
	};

export type CloudProjectAutomationRunsState =
	| { readonly kind: 'loading' }
	| { readonly kind: 'error'; readonly message: string }
	| { readonly kind: 'ready'; readonly runs: readonly ICloudProjectAutomationRun[] };

/**
 * Holds the automations of one project and performs the commands on them. Reading only lists data. Every write keeps
 * one identifier across retries after an unknown outcome, and a write is never sent again after a known failure.
 */
export class CloudProjectAutomationsModel extends Disposable {

	private readonly _onDidChange = this._register(new Emitter<void>());
	readonly onDidChange: Event<void> = this._onDidChange.event;

	private _state: CloudProjectAutomationsState = { kind: 'loading' };
	private _generation = 0;
	private readonly _runs = new Map<string, CloudProjectAutomationRunsState>();
	private readonly _runsGeneration = new Map<string, number>();
	private readonly _busy = new Set<string>();

	constructor(
		readonly projectId: string,
		private readonly _provider: ICloudProjectsDataProvider,
		private readonly _ui: ICloudProjectsWriteUi,
		private readonly _createRequestId: () => string = createCloudProjectsRequestId,
	) {
		super();
	}

	get state(): CloudProjectAutomationsState {
		return this._state;
	}

	getRuns(automationId: string): CloudProjectAutomationRunsState | undefined {
		return this._runs.get(automationId);
	}

	/** Whether a command on the automation, or on the proposal or creation with that key, is in flight. */
	isBusy(key: string): boolean {
		return this._busy.has(key);
	}

	/** Reloads the automations and proposals. A slower earlier refresh never replaces the result of a later one. */
	async refresh(options: { readonly showLoading?: boolean } = {}): Promise<void> {
		const generation = ++this._generation;
		if (options.showLoading) {
			this._setState({ kind: 'loading' });
		}
		const [automations, proposals] = await Promise.allSettled([
			this._provider.listAutomationDetails(this.projectId),
			this._provider.listAutomationProposals(this.projectId),
		]);
		if (generation !== this._generation) {
			return;
		}
		if (automations.status === 'rejected') {
			this._setState(classifyCloudProjectsError(automations.reason) === CloudProjectErrorKind.NotAuthorized
				? { kind: 'notAuthorized' }
				: { kind: 'error', message: automations.reason instanceof Error ? automations.reason.message : String(automations.reason) });
			return;
		}
		this._setState({
			kind: 'ready',
			automations: automations.value,
			proposals: proposals.status === 'fulfilled' ? proposals.value : [],
			proposalsUnavailable: proposals.status === 'rejected',
		});
	}

	async loadRuns(automationId: string): Promise<void> {
		const generation = (this._runsGeneration.get(automationId) ?? 0) + 1;
		this._runsGeneration.set(automationId, generation);
		this._runs.set(automationId, { kind: 'loading' });
		this._onDidChange.fire();
		let next: CloudProjectAutomationRunsState;
		try {
			next = { kind: 'ready', runs: await this._provider.listAutomationRuns(this.projectId, automationId) };
		} catch (error) {
			next = { kind: 'error', message: error instanceof Error ? error.message : String(error) };
		}
		if (this._runsGeneration.get(automationId) === generation && !this._store.isDisposed) {
			this._runs.set(automationId, next);
			this._onDidChange.fire();
		}
	}

	setEnabled(automation: ICloudProjectAutomationDetails, enabled: boolean): Promise<CloudProjectsWriteResult<void>> {
		const label = enabled ? localize('cloudProjects.automations.action.enable', "Enabling the automation") : localize('cloudProjects.automations.action.disable', "Disabling the automation");
		return this._write(automation.automationId, label, commandId => this._provider.setAutomationEnabled(this.projectId, automation.automationId, enabled, { commandId }));
	}

	/** Creates an automation, or updates `automation` when given. */
	save(input: ICloudProjectAutomationInput, automation?: ICloudProjectAutomationDetails): Promise<CloudProjectsWriteResult<ICloudProjectAutomationDetails | undefined>> {
		if (automation) {
			return this._write(automation.automationId, localize('cloudProjects.automations.action.update', "Saving the automation"), commandId => this._provider.updateAutomation(this.projectId, automation.automationId, input, { commandId, version: automation.version }));
		}
		return this._write(CREATE_AUTOMATION_KEY, localize('cloudProjects.automations.action.create', "Creating the automation"), commandId => this._provider.createAutomation(this.projectId, input, { commandId }));
	}

	delete(automation: ICloudProjectAutomationDetails): Promise<CloudProjectsWriteResult<void>> {
		return this._write(automation.automationId, localize('cloudProjects.automations.action.delete', "Deleting the automation"), commandId => this._provider.deleteAutomation(this.projectId, automation.automationId, { commandId, version: automation.version }));
	}

	/** Starts a run. After an unknown outcome the same request identifier is sent again, so the run starts at most once. */
	async run(automation: ICloudProjectAutomationDetails): Promise<CloudProjectsWriteResult<void>> {
		const result = await this._write(automation.automationId, localize('cloudProjects.automations.action.run', "Running the automation"), async requestId => {
			await this._provider.runAutomation(this.projectId, automation.automationId, { requestId });
		}, this._createRequestId);
		if (result.status === CloudProjectsWriteStatus.Succeeded) {
			await this.loadRuns(automation.automationId);
		}
		return result;
	}

	/** Applies or dismisses a proposal. A refusal to apply is reported to the user and leaves the proposal in place. */
	async resolveProposal(proposal: ICloudProjectAutomationProposal, accept: boolean): Promise<CloudProjectsWriteResult<boolean>> {
		if (accept && proposal.requiresPerson) {
			this._ui.showError(personOnlyMessage());
			return { status: CloudProjectsWriteStatus.Failed };
		}
		const label = accept ? localize('cloudProjects.automations.action.apply', "Applying the proposal") : localize('cloudProjects.automations.action.dismiss', "Dismissing the proposal");
		const result = await this._write(proposal.proposalId, label, async commandId => {
			try {
				await this._provider.resolveAutomationProposal(this.projectId, proposal.proposalId, accept, { commandId });
				return true;
			} catch (error) {
				if (accept && isPersonOnlyRefusal(error)) {
					return false;
				}
				throw error;
			}
		});
		if (result.status === CloudProjectsWriteStatus.Succeeded && !result.value) {
			this._ui.showError(personOnlyMessage());
			return { status: CloudProjectsWriteStatus.Failed };
		}
		return result;
	}

	private async _write<T>(key: string, label: string, perform: (id: string) => Promise<T>, createId?: () => string): Promise<CloudProjectsWriteResult<T>> {
		if (this._busy.has(key)) {
			return { status: CloudProjectsWriteStatus.Failed };
		}
		this._busy.add(key);
		this._onDidChange.fire();
		try {
			const result = await runCloudProjectsWrite(this._ui, label, perform, createId);
			if (result.status === CloudProjectsWriteStatus.Succeeded || result.status === CloudProjectsWriteStatus.Conflict || result.status === CloudProjectsWriteStatus.Unknown) {
				await this.refresh();
			}
			return result;
		} finally {
			this._busy.delete(key);
			if (!this._store.isDisposed) {
				this._onDidChange.fire();
			}
		}
	}

	private _setState(state: CloudProjectAutomationsState): void {
		this._state = state;
		this._onDidChange.fire();
	}
}

function personOnlyMessage(): string {
	return localize('cloudProjects.automations.personOnly', "This proposal was not applied. The service refused it, which happens for decisions that only a person can make. Review it in the project on the web instead.");
}
