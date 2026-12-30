/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { alert } from '../../../../../../base/browser/ui/aria/aria.js';
import { Codicon } from '../../../../../../base/common/codicons.js';
import { Disposable, DisposableStore, MutableDisposable } from '../../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../../nls.js';
import { IConfigurationService } from '../../../../../../platform/configuration/common/configuration.js';
import { IDefaultAccountService } from '../../../../../../platform/defaultAccount/common/defaultAccount.js';
import { IDialogService } from '../../../../../../platform/dialogs/common/dialogs.js';
import { IOpenerService } from '../../../../../../platform/opener/common/opener.js';
import { IQuickInputService, IQuickPickItem, IQuickPickSeparator } from '../../../../../../platform/quickinput/common/quickInput.js';
import { IAuthenticationService } from '../../../../../services/authentication/common/authentication.js';
import { IWorkbenchContribution, registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../common/contributions.js';
import { CLOUD_PROJECTS_USE_MOCK_SETTING } from '../../../common/cloudProjectsConstants.js';
import { ICloudProject } from '../common/cloudProjects.js';
import { CloudProjectsApiClient, createCloudProjectsAccessTokenProvider } from '../common/cloudProjectsApi.js';
import { CloudProjectsDataClient, ICloudProjectsDataProvider } from '../common/cloudProjectsDataClient.js';
import { canReplyToCloudProjectInboxEntry, CloudProjectInboxQuestionInput, CloudProjectInboxResponse, getCloudProjectInboxPermission, getCloudProjectInboxResponses, ICloudProjectInboxEntry, ICloudProjectInboxQuestion, ICloudProjectSessionSummary } from '../common/cloudProjectsDataModels.js';
import { CLOUD_PROJECTS_INBOX_TABS, CloudProjectsInboxModel, CloudProjectsInboxTab, getCloudProjectsInboxActionUrl } from '../common/cloudProjectsInboxModel.js';
import { CloudProjectsMockDataClient } from '../common/cloudProjectsMockDataClient.js';
import { CloudProjectsWriteOutcome } from '../common/cloudProjectsViewModelBase.js';
import { CloudProjectsWorkersModel } from '../common/cloudProjectsWorkersModel.js';
import { ICloudProjectsService } from './cloudProjectsService.js';

/** The tree shows the inbox row, with its open count, and opens the section with this identifier. */
const INBOX_SECTION_ID = 'inbox';
const WORKERS_SECTION_ID = 'cloudProjects.workers';

interface IValueItem<T> extends IQuickPickItem {
	readonly value: T;
}

function describeOutcome(outcome: CloudProjectsWriteOutcome): string | undefined {
	switch (outcome.kind) {
		case 'done': return undefined;
		case 'pending': return localize('cloudProjects.outcome.pending', "Your change was accepted and is still being applied.");
		case 'released': return localize('cloudProjects.outcome.released', "This item was released, so your answer was not delivered.");
		case 'refused': return localize('cloudProjects.outcome.refused', "The service did not deliver your answer: {0}", outcome.message);
		case 'unknown': return localize('cloudProjects.outcome.unknown', "The result is not known. Repeat the same action to resend the request safely.");
		case 'stale': return localize('cloudProjects.outcome.stale', "This changed since you opened it. It was reloaded; review it and try again.");
		case 'alreadyResolved': return localize('cloudProjects.outcome.alreadyResolved', "This item was already resolved.");
		case 'answering': return localize('cloudProjects.outcome.answering', "An answer for this item is already being sent.");
		case 'failed': return localize('cloudProjects.outcome.failed', "The request failed: {0}", outcome.message);
	}
}

function tabLabel(tab: CloudProjectsInboxTab, openCount: number): string {
	switch (tab) {
		case 'open': return localize('cloudProjects.inbox.tab.open', "Open ({0})", openCount);
		case 'resolved': return localize('cloudProjects.inbox.tab.resolved', "Resolved");
		case 'snoozed': return localize('cloudProjects.inbox.tab.snoozed', "Snoozed");
	}
}

function kindLabel(item: ICloudProjectInboxEntry): string {
	switch (item.kind) {
		case 'question': return localize('cloudProjects.inbox.kind.question', "Question");
		case 'task': return localize('cloudProjects.inbox.kind.task', "Task");
		case 'review': return localize('cloudProjects.inbox.kind.review', "Review");
		default: return localize('cloudProjects.inbox.kind.other', "Item");
	}
}

/**
 * Presents the Inbox and Workers sections of a project. Both sections only read data when
 * opened; nothing here resumes a sandbox, and the entries do not exist while Cloud Projects is off.
 */
class CloudProjectsInboxWorkersContribution extends Disposable implements IWorkbenchContribution {

	static readonly ID = 'workbench.contrib.cloudProjectsInboxWorkers';

	private readonly _registration = this._register(new MutableDisposable<DisposableStore>());

	constructor(
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IConfigurationService private readonly _configurationService: IConfigurationService,
		@IAuthenticationService private readonly _authenticationService: IAuthenticationService,
		@IDefaultAccountService private readonly _defaultAccountService: IDefaultAccountService,
		@IQuickInputService private readonly _quickInputService: IQuickInputService,
		@IOpenerService private readonly _openerService: IOpenerService,
		@IDialogService private readonly _dialogService: IDialogService,
	) {
		super();
		this._update();
		this._register(this._cloudProjectsService.onDidChangeEnabled(() => this._update()));
	}

	private _update(): void {
		this._registration.clear();
		if (!this._cloudProjectsService.enabled) {
			return;
		}
		const store = new DisposableStore();
		this._registration.value = store;
		store.add(this._cloudProjectsService.registerSection({
			id: INBOX_SECTION_ID, label: localize('cloudProjects.inbox', "Inbox"), icon: Codicon.inbox, order: 10,
			open: project => void this._openInbox(project),
		}));
		store.add(this._cloudProjectsService.registerSection({
			id: WORKERS_SECTION_ID, label: localize('cloudProjects.workers', "Manage Workers"), icon: Codicon.organization, order: 20,
			open: project => void this._openWorkers(project),
		}));
	}

	private _getProvider(): ICloudProjectsDataProvider {
		return this._configurationService.getValue<boolean>(CLOUD_PROJECTS_USE_MOCK_SETTING) === true
			? new CloudProjectsMockDataClient()
			: new CloudProjectsDataClient(new CloudProjectsApiClient(createCloudProjectsAccessTokenProvider(this._authenticationService, this._defaultAccountService)));
	}

	private _report(outcome: CloudProjectsWriteOutcome): void {
		const message = describeOutcome(outcome);
		if (message) {
			alert(message);
			this._quickInputService.pick([{ label: message }], { placeHolder: message, ignoreFocusLost: true });
		}
	}

	//#region Inbox

	private async _openInbox(project: ICloudProject): Promise<void> {
		const model = new CloudProjectsInboxModel(this._getProvider(), project.projectId);
		try {
			await model.refresh();
			for (; ;) {
				type Pick = IValueItem<{ tab: CloudProjectsInboxTab } | { item: ICloudProjectInboxEntry } | { more: true }>;
				const picks: (Pick | IQuickPickSeparator)[] = CLOUD_PROJECTS_INBOX_TABS.map(tab => ({
					label: tabLabel(tab, model.openCount),
					description: tab === model.tab ? localize('cloudProjects.inbox.currentTab', "Current") : undefined,
					value: { tab },
				}));
				picks.push({ type: 'separator', label: model.loadError ?? (model.hasMore ? localize('cloudProjects.inbox.more', "More items may be waiting.")
					: model.items.length ? undefined : localize('cloudProjects.inbox.empty', "Nothing here.")) });
				for (const item of model.items) {
					picks.push({ label: item.title || kindLabel(item), description: kindLabel(item), detail: item.body?.slice(0, 200), value: { item } });
				}
				if (model.hasMore) {
					picks.push({ label: localize('cloudProjects.inbox.loadMore', "Load More"), value: { more: true } });
				}
				const picked = await this._quickInputService.pick<Pick>(picks, {
					placeHolder: localize('cloudProjects.inbox.placeholder', "Inbox for {0}", project.name),
					ignoreFocusLost: true,
				});
				if (!picked) {
					return;
				}
				const value = picked.value;
				if ('tab' in value) {
					await model.setTab(value.tab);
				} else if ('more' in value) {
					await model.loadMore();
				} else {
					await this._openInboxItem(project, model, value.item);
				}
			}
		} finally {
			model.dispose();
			// Answers and snoozes change the count the tree shows.
			void this._cloudProjectsService.model.refresh();
		}
	}

	/** Asks every question of an item by its kind. Returns `undefined` when the user cancels. */
	private async _collectAnswers(questions: readonly ICloudProjectInboxQuestion[]): Promise<Record<string, CloudProjectInboxQuestionInput> | undefined> {
		const inputs: Record<string, CloudProjectInboxQuestionInput> = {};
		for (const question of questions) {
			const prompt = question.text || question.title || localize('cloudProjects.inbox.question', "Question");
			const placeHolder = question.required ? prompt : localize('cloudProjects.inbox.optional', "{0} (optional)", prompt);
			switch (question.kind) {
				case 'single-select':
				case 'multi-select': {
					const items = question.choices.map((choice): IQuickPickItem => ({ label: choice.label, id: choice.id }));
					if (question.kind === 'multi-select') {
						const picked = await this._quickInputService.pick(items, { placeHolder, canPickMany: true, ignoreFocusLost: true });
						if (!picked) {
							return undefined;
						}
						inputs[question.id] = picked.map(p => p.id ?? '');
					} else {
						const picked = await this._quickInputService.pick(items, { placeHolder, ignoreFocusLost: true });
						if (!picked) {
							return undefined;
						}
						inputs[question.id] = picked.id;
					}
					break;
				}
				case 'boolean': {
					const picked = await this._quickInputService.pick<IValueItem<boolean>>([{ label: localize('cloudProjects.inbox.yes', "Yes"), value: true }, { label: localize('cloudProjects.inbox.no', "No"), value: false }], { placeHolder, ignoreFocusLost: true });
					if (!picked) {
						return undefined;
					}
					inputs[question.id] = picked.value;
					break;
				}
				case 'text':
				case 'number':
				case 'integer': {
					const text = await this._quickInputService.input({ prompt: placeHolder, ignoreFocusLost: true });
					if (text === undefined) {
						return undefined;
					}
					inputs[question.id] = question.kind === 'text' ? text : (text.trim() ? Number(text) : undefined);
					break;
				}
				default:
					break;
			}
		}
		return inputs;
	}

	private async _openInboxItem(project: ICloudProject, model: CloudProjectsInboxModel, item: ICloudProjectInboxEntry): Promise<void> {
		type Action = { answer: true } | { review: true } | { respond: CloudProjectInboxResponse } | { reply: true } | { snooze: true | null } | { url: string } | { openSession: true } | { info: true };
		const picks: IValueItem<Action>[] = [];
		const permission = getCloudProjectInboxPermission(item);
		if (item.state === 'open' || item.state === 'snoozed') {
			if (permission.isPermission) {
				if (permission.canAllow) {
					picks.push({ label: localize('cloudProjects.inbox.reviewAllow', "Review Request…"), description: localize('cloudProjects.inbox.reviewAllowHint', "Shows the full request before you can allow it"), value: { review: true } });
				} else {
					picks.push({ label: localize('cloudProjects.inbox.requestUnavailable', "The full request isn't available here."), value: { info: true } });
					if (item.sessionId) {
						picks.push({ label: localize('cloudProjects.inbox.openSession', "Open Session"), value: { openSession: true } });
					}
				}
				picks.push({ label: localize('cloudProjects.inbox.deny', "Deny"), value: { respond: 'decline' } });
			} else {
				if (item.answerable && item.questions.length > 0) {
					picks.push({ label: localize('cloudProjects.inbox.answer', "Answer…"), value: { answer: true } });
				}
				for (const response of getCloudProjectInboxResponses(item)) {
					if (item.kind === 'task' || response !== 'accept') {
						picks.push({ label: responseLabel(item.kind, response), value: { respond: response } });
					}
				}
			}
			if (canReplyToCloudProjectInboxEntry(item)) {
				picks.push({ label: localize('cloudProjects.inbox.reply', "Reply…"), value: { reply: true } });
			}
			if (item.state === 'open') {
				picks.push({ label: localize('cloudProjects.inbox.snooze', "Snooze…"), value: { snooze: true } });
			} else if (item.state === 'snoozed') {
				picks.push({ label: localize('cloudProjects.inbox.clearSnooze', "Clear Snooze"), value: { snooze: null } });
			}
		}
		for (const action of item.actions) {
			const url = getCloudProjectsInboxActionUrl(action);
			if (url) {
				picks.push({
					label: action.kind === 'approve' ? localize('cloudProjects.inbox.approveOnGitHub', "Approve on GitHub")
						: action.kind === 'merge' ? localize('cloudProjects.inbox.mergeOnGitHub', "Merge on GitHub")
							: localize('cloudProjects.inbox.openOnGitHub', "Open on GitHub"),
					description: url,
					value: { url },
				});
			}
		}
		const picked = await this._quickInputService.pick(picks, { placeHolder: item.title || kindLabel(item), ignoreFocusLost: true });
		if (!picked) {
			return;
		}
		const action = picked.value;
		if ('url' in action) {
			await this._openerService.open(action.url, { openExternal: true });
		} else if ('answer' in action) {
			const inputs = await this._collectAnswers(item.questions);
			if (inputs) {
				this._report(await model.answer(item, inputs));
			}
		} else if ('review' in action) {
			const result = await this._dialogService.prompt({
				type: 'warning',
				message: item.title || localize('cloudProjects.inbox.permissionTitle', "Permission Request"),
				detail: item.requestText,
				buttons: [{ label: localize('cloudProjects.inbox.allow', "Allow"), run: () => 'accept' as const }, { label: localize('cloudProjects.inbox.deny', "Deny"), run: () => 'decline' as const }],
				cancelButton: true,
			});
			if (result.result) {
				this._report(await model.respond(item, result.result));
			}
		} else if ('openSession' in action) {
			if (item.sessionId) {
				this._cloudProjectsService.requestOpenSession({ project, sessionId: item.sessionId });
			}
		} else if ('info' in action) {
			return;
		} else if ('respond' in action) {
			this._report(await model.respond(item, action.respond));
		} else if ('reply' in action) {
			const text = await this._quickInputService.input({ prompt: localize('cloudProjects.inbox.replyPrompt', "Your reply"), ignoreFocusLost: true });
			if (text) {
				this._report(await model.reply(item, text));
			}
		} else if (action.snooze === null) {
			this._report(await model.snooze(item.itemId, null));
		} else {
			const until = await this._pickSnoozeUntil();
			if (until) {
				this._report(await model.snooze(item.itemId, until));
			}
		}
	}

	private async _pickSnoozeUntil(): Promise<string | undefined> {
		const hour = 60 * 60 * 1000;
		const options: IValueItem<number>[] = [
			{ label: localize('cloudProjects.snooze.hour', "In 1 Hour"), value: hour },
			{ label: localize('cloudProjects.snooze.day', "Tomorrow"), value: 24 * hour },
			{ label: localize('cloudProjects.snooze.week', "In 1 Week"), value: 7 * 24 * hour },
		];
		const picked = await this._quickInputService.pick(options, { placeHolder: localize('cloudProjects.snooze.placeholder', "Snooze Until"), ignoreFocusLost: true });
		return picked ? new Date(Date.now() + picked.value).toISOString() : undefined;
	}

	//#endregion

	//#region Workers

	private async _openWorkers(project: ICloudProject): Promise<void> {
		const coordinatorSessionId = project.coordinator?.sessionId;
		if (!coordinatorSessionId) {
			alert(localize('cloudProjects.workers.noCoordinator', "This project has no coordinator yet, so it has no workers."));
			return;
		}
		const model = new CloudProjectsWorkersModel(this._getProvider(), coordinatorSessionId);
		try {
			await model.refresh();
			for (; ;) {
				type Pick = IValueItem<{ view: 'active' | 'archived' } | { worker: ICloudProjectSessionSummary }>;
				const picks: (Pick | IQuickPickSeparator)[] = [
					{ label: localize('cloudProjects.workers.active', "Active"), description: model.view === 'active' ? localize('cloudProjects.workers.current', "Current") : undefined, value: { view: 'active' } },
					{ label: localize('cloudProjects.workers.archived', "Archived"), description: model.view === 'archived' ? localize('cloudProjects.workers.current', "Current") : undefined, value: { view: 'archived' } },
					{ type: 'separator', label: model.loadError ?? (model.workers.length ? undefined : localize('cloudProjects.workers.empty', "No workers.")) },
				];
				for (const worker of model.workers) {
					picks.push({ label: worker.title || worker.sessionId, description: worker.status, value: { worker } });
				}
				const picked = await this._quickInputService.pick<Pick>(picks, {
					placeHolder: localize('cloudProjects.workers.placeholder', "Workers for {0}", project.name),
					ignoreFocusLost: true,
				});
				if (!picked) {
					return;
				}
				const value = picked.value;
				if ('view' in value) {
					await model.setView(value.view);
				} else if (await this._openWorker(project, model, value.worker)) {
					return;
				}
			}
		} finally {
			model.dispose();
		}
	}

	/** @returns true if a chat was opened and the list should close. */
	private async _openWorker(project: ICloudProject, model: CloudProjectsWorkersModel, worker: ICloudProjectSessionSummary): Promise<boolean> {
		type Action = 'open' | 'message' | 'rename' | 'archive' | 'unarchive';
		const picks: IValueItem<Action>[] = [{ label: localize('cloudProjects.worker.open', "Open Chat"), value: 'open' }];
		if (model.view === 'active') {
			picks.push(
				{ label: localize('cloudProjects.worker.message', "Send Message…"), value: 'message' },
				{ label: localize('cloudProjects.worker.rename', "Rename…"), value: 'rename' },
				{ label: model.isRunning(worker) ? localize('cloudProjects.worker.archiveRunning', "Cancel and Archive") : localize('cloudProjects.worker.archive', "Archive"), value: 'archive' },
			);
		} else {
			picks.push({ label: localize('cloudProjects.worker.unarchive', "Unarchive"), value: 'unarchive' });
		}
		const picked = await this._quickInputService.pick(picks, { placeHolder: worker.title || worker.sessionId, ignoreFocusLost: true });
		switch (picked?.value) {
			case 'open':
				// Opening shows the conversation only; the sandbox starts when the user sends input.
				this._cloudProjectsService.requestOpenSession({ project, sessionId: worker.sessionId });
				return true;
			case 'message': {
				const text = await this._quickInputService.input({ prompt: localize('cloudProjects.worker.messagePrompt', "Message to the worker"), ignoreFocusLost: true });
				if (text) {
					this._report(await model.message(worker.sessionId, text));
				}
				return false;
			}
			case 'rename': {
				const title = await this._quickInputService.input({ prompt: localize('cloudProjects.worker.renamePrompt', "New name"), value: worker.title, ignoreFocusLost: true });
				if (title) {
					this._report(await model.rename(worker.sessionId, title));
				}
				return false;
			}
			case 'archive':
				this._report(await model.archive(worker));
				return false;
			case 'unarchive':
				this._report(await model.unarchive(worker.sessionId));
				return false;
			default:
				return false;
		}
	}

	//#endregion
}

registerWorkbenchContribution2(CloudProjectsInboxWorkersContribution.ID, CloudProjectsInboxWorkersContribution, WorkbenchPhase.AfterRestored);

function responseLabel(kind: string, response: CloudProjectInboxResponse): string {
	if (kind === 'task') {
		return response === 'accept' ? localize('cloudProjects.inbox.taskDone', "Mark Done")
			: response === 'decline' ? localize('cloudProjects.inbox.taskWontDo', "Won't Do")
				: localize('cloudProjects.inbox.taskDismiss', "Dismiss");
	}
	return response === 'decline' ? localize('cloudProjects.inbox.decline', "Decline") : localize('cloudProjects.inbox.dismiss', "Dismiss");
}

