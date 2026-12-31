/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Codicon } from '../../../../../base/common/codicons.js';
import { Emitter, Event } from '../../../../../base/common/event.js';
import { Disposable, DisposableStore } from '../../../../../base/common/lifecycle.js';
import { ThemeIcon } from '../../../../../base/common/themables.js';
import { localize } from '../../../../../nls.js';
import { IDialogService } from '../../../../../platform/dialogs/common/dialogs.js';
import { InstantiationType, registerSingleton } from '../../../../../platform/instantiation/common/extensions.js';
import { createDecorator } from '../../../../../platform/instantiation/common/instantiation.js';
import { INotificationService } from '../../../../../platform/notification/common/notification.js';
import { IStorageService, StorageScope, StorageTarget } from '../../../../../platform/storage/common/storage.js';
import { IQuickInputButton, IQuickInputService, IQuickPickItem } from '../../../../../platform/quickinput/common/quickInput.js';
import { ICloudProject, ICloudProjectRepository } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { getCloudProjectAutonomyOptions, getCloudProjectDefaultAutonomy } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutonomy.js';
import { CLOUD_PROJECT_MAX_REPOSITORIES, getCloudProjectRepositoryOwner, canEditCloudProjectRepositories, canRemoveCloudProjectRepository, CloudProjectRepositoryAddProblem, getCloudProjectRepositoryAddProblem } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsRepositoryRules.js';
import { CloudProjectsApiError } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsApiError.js';
import { CloudProjectCreateOutcome, createCloudProjectCreatePlan, describeCloudProjectCreateError, describeCloudProjectRepositorySearchError, getCloudProjectNameFromMessage, ICloudProjectCreatePlan, runCloudProjectCreate, validateCloudProjectName } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsCreateFlow.js';
import { cloudProjectIcon, getCloudProjectIconChoices, ICloudProjectsManagement, ICloudProjectRepositorySearchPage, classifyCloudProjectsError, CloudProjectErrorKind } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsManagement.js';
import { IProductService } from '../../../../../platform/product/common/productService.js';
import { createCloudProjectsLink } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsLinks.js';
import { IClipboardService } from '../../../../../platform/clipboard/common/clipboardService.js';
import { ICloudProjectsPinState, parseCloudProjectIdList, recordOpenedCloudProject, togglePinnedCloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsPins.js';
import { ICloudProjectsWriteUi, runCloudProjectsWrite } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsWriteRunner.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { createCloudProjectsWriteUi } from './cloudProjectsWriteUi.js';

const MAX_PROJECT_NAME_LENGTH = 100;
const PINNED_STORAGE_KEY = 'cloudProjects.pinned';
const RECENT_STORAGE_KEY = 'cloudProjects.recent';
const CREATE_PLAN_STORAGE_KEY = 'cloudProjects.pendingCreate';
const colorChoices: readonly string[] = ['#e5534b', '#e0823d', '#c69026', '#57ab5a', '#39c5cf', '#539bf5', '#986ee2', '#e275ad'];

export const ICloudProjectsActionsService = createDecorator<ICloudProjectsActionsService>('cloudProjectsActionsService');

/** The commands a user runs on projects. Each one reads the current state first and refreshes the tree afterwards. */
export interface ICloudProjectsActionsService {
	readonly _serviceBrand: undefined;
	createProject(): Promise<void>;
	renameProject(project: ICloudProject): Promise<void>;
	changeAppearance(project: ICloudProject): Promise<void>;
	deleteProject(project: ICloudProject): Promise<void>;
	addRepositories(project: ICloudProject): Promise<void>;
	/** Removes the given repository, or asks which one to remove when none is given. */
	removeRepository(project: ICloudProject, repository?: ICloudProjectRepository): Promise<void>;
	/** The projects pinned and recently opened on this device. */
	readonly onDidChangePins: Event<void>;
	getPinState(): ICloudProjectsPinState;
	togglePinned(project: ICloudProject): void;
	/** Copies the project's web link when the service gave one. */
	copyLink(project: ICloudProject): Promise<void>;
	/** Copies the link that opens an owned project in this app. It carries only the project's id. */
	copyAppLink(project: ICloudProject): Promise<void>;
	recordOpened(project: ICloudProject): void;
}

interface IRepositoryItem extends IQuickPickItem {
	readonly repository: ICloudProjectRepository;
}

function validateName(name: string): string | undefined {
	return validateCloudProjectName(name, MAX_PROJECT_NAME_LENGTH);
}

class CloudProjectsActionsService extends Disposable implements ICloudProjectsActionsService {

	declare readonly _serviceBrand: undefined;

	private readonly _ui: ICloudProjectsWriteUi;

	private readonly _onDidChangePins = this._register(new Emitter<void>());
	readonly onDidChangePins = this._onDidChangePins.event;

	constructor(
		@ICloudProjectsService private readonly cloudProjectsService: ICloudProjectsService,
		@IQuickInputService private readonly quickInputService: IQuickInputService,
		@IDialogService private readonly dialogService: IDialogService,
		@INotificationService private readonly notificationService: INotificationService,
		@IClipboardService private readonly clipboardService: IClipboardService,
		@IStorageService private readonly storageService: IStorageService,
		@IProductService private readonly productService: IProductService,
	) {
		super();
		this._ui = createCloudProjectsWriteUi(this.dialogService, this.notificationService);
	}

	getPinState(): ICloudProjectsPinState {
		return {
			pinned: parseCloudProjectIdList(this.storageService.get(PINNED_STORAGE_KEY, StorageScope.PROFILE)),
			recent: parseCloudProjectIdList(this.storageService.get(RECENT_STORAGE_KEY, StorageScope.PROFILE)),
		};
	}

	async copyLink(project: ICloudProject): Promise<void> {
		if (project.link) {
			await this.clipboardService.writeText(project.link);
		}
	}

	async copyAppLink(project: ICloudProject): Promise<void> {
		await this.clipboardService.writeText(createCloudProjectsLink(this.productService.urlProtocol, project.projectId));
	}

	togglePinned(project: ICloudProject): void {
		this._storeIds(PINNED_STORAGE_KEY, togglePinnedCloudProject(this.getPinState().pinned, project.projectId));
	}

	recordOpened(project: ICloudProject): void {
		this._storeIds(RECENT_STORAGE_KEY, recordOpenedCloudProject(this.getPinState().recent, project.projectId));
	}

	private _storeIds(key: string, ids: readonly string[]): void {
		this.storageService.store(key, JSON.stringify(ids), StorageScope.PROFILE, StorageTarget.MACHINE);
		this._onDidChangePins.fire();
	}

	private get _management(): ICloudProjectsManagement {
		return this.cloudProjectsService.management;
	}

	private _canWrite(): boolean {
		if (!this.cloudProjectsService.model.writable) {
			this.notificationService.info(localize('cloudProjects.readOnly', "Your account can't change Cloud Projects."));
			return false;
		}
		return true;
	}

	private async _write<T>(label: string, perform: (commandId: string) => Promise<T>) {
		const result = await runCloudProjectsWrite(this._ui, label, perform);
		// Whatever happened, the service is the source of truth now, so reload rather than guess.
		await this.cloudProjectsService.model.refresh();
		return result;
	}

	async createProject(): Promise<void> {
		if (!this._canWrite()) {
			return;
		}
		const saved = this._loadPlan();
		if (saved) {
			const choice = await this._askResume(saved);
			if (choice === 'cancel') {
				return;
			}
			if (choice === 'continue') {
				await this._runCreate(saved);
				return;
			}
			this._savePlan(undefined);
		}
		// The first message is required, and the project is named after its first line, as on the web.
		const firstMessage = await this.quickInputService.input({
			title: localize('cloudProjects.create.firstMessage.title', "Create Project"),
			prompt: localize('cloudProjects.create.firstMessage', "Tell the coordinator what the project is for. Its first line names the project."),
			validateInput: async value => value.trim() ? null : localize('cloudProjects.create.firstMessage.empty', "Enter a first message."),
		});
		if (firstMessage === undefined || !firstMessage.trim()) {
			return;
		}
		const repositories = await this._pickRepositories(localize('cloudProjects.create.repositories', "Select the repositories of the project (optional)"), new Set());
		if (!repositories || this._reportRepositoryProblem([], repositories)) {
			return;
		}
		const autonomyItems = getCloudProjectAutonomyOptions().map(option => ({ label: option.label, value: option.value }));
		const autonomy = await this.quickInputService.pick<IQuickPickItem & { value: string }>(
			autonomyItems,
			{ activeItem: autonomyItems.find(item => item.value === getCloudProjectDefaultAutonomy()), title: localize('cloudProjects.create.autonomy', "How Much Should Sessions Do on Their Own?"), placeHolder: localize('cloudProjects.create.autonomy.placeholder', "Select how independently sessions act") },
		);
		if (!autonomy) {
			return;
		}
		await this._runCreate(createCloudProjectCreatePlan({
			name: getCloudProjectNameFromMessage(firstMessage, this._projectNames(), MAX_PROJECT_NAME_LENGTH),
			repositoryIds: repositories.map(repository => repository.repositoryId),
			firstMessage: firstMessage.trim(),
			autonomy: autonomy.value,
		}));
	}

	private _projectNames(): string[] {
		const state = this.cloudProjectsService.model.state;
		return state.kind === 'ready' ? state.projects.map(project => project.name) : [];
	}

	private async _askResume(plan: ICloudProjectCreatePlan): Promise<'continue' | 'startOver' | 'cancel'> {
		const { result } = await this.dialogService.prompt<'continue' | 'startOver' | 'cancel'>({
			type: 'question',
			message: localize('cloudProjects.create.resume.message', "Finish creating the project \"{0}\"?", plan.name),
			detail: localize('cloudProjects.create.resume.detail', "An earlier attempt didn't finish. Continuing picks up where it stopped and doesn't create a second project."),
			buttons: [
				{ label: localize({ key: 'cloudProjects.create.resume.continue', comment: ['&& denotes a mnemonic'] }, "&&Continue"), run: () => 'continue' },
				{ label: localize({ key: 'cloudProjects.create.resume.startOver', comment: ['&& denotes a mnemonic'] }, "&&Start Over"), run: () => 'startOver' },
			],
			cancelButton: { label: localize('cloudProjects.create.resume.cancel', "Cancel"), run: () => 'cancel' },
		});
		return result ?? 'cancel';
	}

	/** Runs the creation steps; a step that fails keeps the saved plan so the next attempt continues there. */
	private async _runCreate(plan: ICloudProjectCreatePlan): Promise<void> {
		const management = this._management;
		const outcome = await runCloudProjectCreate(plan, {
			// After an unknown outcome the same body goes out again with the same command identifier, which returns the same project.
			create: async request => {
				const project = await management.createProject(request);
				if (!project?.projectId) {
					throw new CloudProjectsApiError(localize('cloudProjects.create.noProject', "The service did not say which project was created."), 'unknown_outcome', undefined, true);
				}
				return { projectId: project.projectId, coordinatorSessionId: project.coordinator?.sessionId };
			},
			getCoordinatorSessionId: async projectId => (await management.getProject(projectId))?.coordinator?.sessionId,
			sendFirstMessage: (sessionId, commandId, text) => management.sendFirstMessage(sessionId, commandId, text),
			wasCommandAccepted: commandId => management.wasCommandAccepted(commandId),
			ensureAutonomy: (projectId, autonomy, commandId) => management.ensureProjectAutonomy(projectId, autonomy, commandId),
		}, { load: () => this._loadPlan(), save: saved => this._savePlan(saved) });
		await this.cloudProjectsService.model.refresh();
		switch (outcome.kind) {
			case 'done':
				return;
			case 'waitingForCoordinator':
				this.notificationService.info(localize('cloudProjects.create.waiting', "The project was created. Its coordinator isn't ready yet, so the first message wasn't sent. Choose Create Project again to continue."));
				return;
			case 'failed':
				await this._reportCreateFailure(outcome);
				return;
		}
	}

	private async _reportCreateFailure(outcome: Extract<CloudProjectCreateOutcome, { kind: 'failed' }>): Promise<void> {
		const kind = classifyCloudProjectsError(outcome.error);
		const reason = describeCloudProjectCreateError(outcome.error) ?? (outcome.error instanceof Error ? outcome.error.message : String(outcome.error));
		if (!outcome.projectId) {
			// Nothing was created; only a definite refusal can't be finished by trying again.
			const refused = outcome.error instanceof CloudProjectsApiError && !outcome.error.outcomeUnknown && outcome.error.status !== undefined && outcome.error.status >= 400;
			if (refused || kind !== CloudProjectErrorKind.OutcomeUnknown && kind !== CloudProjectErrorKind.Other) {
				this._savePlan(undefined);
			}
			this.notificationService.error(kind === CloudProjectErrorKind.OutcomeUnknown
				? localize('cloudProjects.create.unknownOutcome', "It is not known whether the project was created. Choose Create Project again to continue; it won't create a second project.")
				: localize('cloudProjects.create.failed', "The project could not be created: {0}", reason));
			return;
		}
		// The project exists, so the plan stays until the person continues or discards it.
		const stepLabel = outcome.step === 'send'
			? localize('cloudProjects.create.step.send', "sending the first message")
			: localize('cloudProjects.create.step.autonomy', "setting the autonomy");
		const projectId = outcome.projectId;
		const { result } = await this.dialogService.prompt<'continue' | 'open' | 'later'>({
			type: 'warning',
			message: localize('cloudProjects.create.partial.message', "The project was created, but {0} failed.", stepLabel),
			detail: kind === CloudProjectErrorKind.OutcomeUnknown
				? localize('cloudProjects.create.partial.unknown', "It is not known whether that step worked. Continuing tries it again without creating a second project.")
				: reason,
			buttons: [
				{ label: localize({ key: 'cloudProjects.create.partial.continue', comment: ['&& denotes a mnemonic'] }, "&&Continue"), run: () => 'continue' },
				{ label: localize({ key: 'cloudProjects.create.partial.open', comment: ['&& denotes a mnemonic'] }, "&&Open Project"), run: () => 'open' },
			],
			cancelButton: { label: localize('cloudProjects.create.partial.later', "Later"), run: () => 'later' },
		});
		if (result === 'continue') {
			const plan = this._loadPlan();
			if (plan) {
				await this._runCreate(plan);
			}
		} else if (result === 'open') {
			const project = await this._management.getProject(projectId);
			if (project?.coordinator?.sessionId) {
				this.cloudProjectsService.requestOpenSession({ project, sessionId: project.coordinator.sessionId });
			} else {
				this.notificationService.info(localize('cloudProjects.create.partial.notReady', "The project's coordinator isn't ready yet. Try again in a moment."));
			}
		}
	}

	private _loadPlan(): ICloudProjectCreatePlan | undefined {
		try {
			const raw = this.storageService.get(CREATE_PLAN_STORAGE_KEY, StorageScope.PROFILE);
			const plan = raw ? JSON.parse(raw) as Partial<ICloudProjectCreatePlan> : undefined;
			return plan && typeof plan.name === 'string' && typeof plan.createCommandId === 'string' && typeof plan.sendCommandId === 'string' && typeof plan.autonomyCommandId === 'string' && Array.isArray(plan.repositoryIds) && plan.createRequest && typeof plan.createRequest.commandId === 'string'
				? plan as ICloudProjectCreatePlan : undefined;
		} catch {
			return undefined;
		}
	}

	private _savePlan(plan: ICloudProjectCreatePlan | undefined): void {
		if (plan) {
			this.storageService.store(CREATE_PLAN_STORAGE_KEY, JSON.stringify(plan), StorageScope.PROFILE, StorageTarget.MACHINE);
		} else {
			this.storageService.remove(CREATE_PLAN_STORAGE_KEY, StorageScope.PROFILE);
		}
	}

	async renameProject(project: ICloudProject): Promise<void> {
		if (!this._canWrite()) {
			return;
		}
		const name = await this.quickInputService.input({
			title: localize('cloudProjects.rename.title', "Rename Project"),
			value: project.name,
			validateInput: async value => validateName(value) ?? null,
		});
		if (name === undefined || name.trim() === project.name) {
			return;
		}
		await this._write(localize('cloudProjects.rename.label', "Renaming the project"), commandId => this._management.renameProject(project.projectId, name.trim(), commandId));
	}

	async changeAppearance(project: ICloudProject): Promise<void> {
		if (!this._canWrite()) {
			return;
		}
		const icon = await this.quickInputService.pick<IQuickPickItem & { value: string | undefined }>(
			getCloudProjectIconChoices().map(choice => ({ label: `$(${cloudProjectIcon(choice).id}) ${choice}`, value: choice })),
			{ title: localize('cloudProjects.appearance.icon', "Select an Icon"), placeHolder: localize('cloudProjects.appearance.icon.placeholder', "Select an icon for the project") },
		);
		if (!icon) {
			return;
		}
		const color = await this.quickInputService.pick<IQuickPickItem & { value: string | undefined }>([
			{ label: localize('cloudProjects.appearance.noColor', "No Color"), value: undefined },
			...colorChoices.map(value => ({ label: value, value })),
		], { title: localize('cloudProjects.appearance.color', "Select a Color") });
		if (!color) {
			return;
		}
		await this._write(localize('cloudProjects.appearance.label', "Changing the appearance"), commandId => this._management.setAppearance(project.projectId, { icon: icon.value, color: color.value }, commandId));
	}

	/** Deleting stays available when the account can't change projects. */
	async deleteProject(project: ICloudProject): Promise<void> {
		if (project.orchestrator) {
			// The project that runs the others is never offered for deletion.
			this.notificationService.info(localize('cloudProjects.delete.notAllowed', "This project can't be deleted."));
			return;
		}
		const { confirmed } = await this.dialogService.confirm({
			type: 'warning',
			message: localize('cloudProjects.delete.message', "Delete this project?"),
			detail: localize('cloudProjects.delete.detail', "Deleting stops the project and archives its agent and sessions. This can't be undone."),
			primaryButton: localize({ key: 'cloudProjects.delete.confirm', comment: ['&& denotes a mnemonic'] }, "&&Delete"),
		});
		if (!confirmed) {
			return;
		}
		await this._write(localize('cloudProjects.delete.label', "Deleting the project"), commandId => this._management.deleteProject(project.projectId, commandId));
	}

	private _canEditRepositories(project: ICloudProject): boolean {
		if (!this._canWrite()) {
			return false;
		}
		if (!canEditCloudProjectRepositories(project, true)) {
			this.notificationService.info(localize('cloudProjects.repositories.notEditable', "The repositories of this project can't be changed here."));
			return false;
		}
		return true;
	}

	async addRepositories(project: ICloudProject): Promise<void> {
		if (!this._canEditRepositories(project)) {
			return;
		}
		const current = await this._readRepositories(project);
		if (!current) {
			return;
		}
		const repositories = await this._pickRepositories(
			localize('cloudProjects.addRepositories.title', "Select Repositories to Add"),
			new Set(current.repositories.map(repository => repository.repositoryId)),
			current.repositories.length ? getCloudProjectRepositoryOwner(current.repositories[0].fullName) : undefined,
			localize('cloudProjects.addRepositories.connects', "A repository that isn't connected yet is connected when you add it."),
		);
		if (!repositories?.length) {
			return;
		}
		if (this._reportRepositoryProblem(current.repositories, repositories)) {
			return;
		}
		await this._write(localize('cloudProjects.addRepositories.label', "Adding the repositories"), commandId => this._management.addRepositories(project.projectId, repositories.map(repository => repository.repositoryId), commandId));
	}

	/** Tells the person why the repositories cannot be selected; the rules are the same for creating a project and for adding to one. */
	private _reportRepositoryProblem(current: readonly ICloudProjectRepository[], added: readonly ICloudProjectRepository[]): boolean {
		const problem = getCloudProjectRepositoryAddProblem(current, added);
		if (problem) {
			this.notificationService.info(problem === CloudProjectRepositoryAddProblem.TooMany
				? localize('cloudProjects.addRepositories.tooMany', "A project can have at most {0} repositories.", CLOUD_PROJECT_MAX_REPOSITORIES)
				: localize('cloudProjects.addRepositories.mixedOwners', "All repositories of a project must belong to the same GitHub owner."));
		}
		return problem !== undefined;
	}

	async removeRepository(project: ICloudProject, repository?: ICloudProjectRepository): Promise<void> {
		if (!this._canEditRepositories(project)) {
			return;
		}
		const current = await this._readRepositories(project);
		if (!current) {
			return;
		}
		if (!canRemoveCloudProjectRepository(current.repositories.length)) {
			this.notificationService.info(localize('cloudProjects.removeRepository.last', "A project needs at least one repository, so the last one can't be removed."));
			return;
		}
		const picked = repository
			? { repository }
			: await this.quickInputService.pick<IRepositoryItem>(
				current.repositories.map(candidate => ({ label: candidate.fullName, repository: candidate })),
				{ title: localize('cloudProjects.removeRepository.title', "Select a Repository to Remove") },
			);
		if (!picked) {
			return;
		}
		const { confirmed } = await this.dialogService.confirm({
			message: localize('cloudProjects.removeRepository.message', "Remove \"{0}\" from the project \"{1}\"?", picked.repository.fullName, project.name),
			detail: localize('cloudProjects.removeRepository.detail', "Removing a repository doesn't stop sessions already running in it."),
			primaryButton: localize({ key: 'cloudProjects.removeRepository.confirm', comment: ['&& denotes a mnemonic'] }, "&&Remove"),
		});
		if (!confirmed) {
			return;
		}
		// The removal is conditional on the list that was just read. If it changed, the write is refused and not sent again.
		await this._write(localize('cloudProjects.removeRepository.label', "Removing the repository"), commandId => this._management.removeRepository(project.projectId, picked.repository.repositoryId, current.etag, commandId));
	}

	private async _readRepositories(project: ICloudProject) {
		try {
			return await this._management.listRepositories(project.projectId);
		} catch (error) {
			this.notificationService.error(localize('cloudProjects.repositories.readFailed', "The repositories of the project couldn't be loaded: {0}", error instanceof Error ? error.message : String(error)));
			await this.cloudProjectsService.model.refresh();
			return undefined;
		}
	}

	/** Lets the user search for repositories and select several. Selections survive changes to the search text. */
	private _pickRepositories(title: string, exclude: ReadonlySet<string>, owner?: string, note?: string): Promise<readonly ICloudProjectRepository[] | undefined> {
		const store = new DisposableStore();
		const picker = store.add(this.quickInputService.createQuickPick<IRepositoryItem>({ useSeparators: false }));
		picker.title = title;
		picker.canSelectMany = true;
		picker.description = note;
		picker.matchOnDescription = true;
		picker.placeholder = localize('cloudProjects.repositories.search', "Search for repositories");
		const selected = new Map<string, IRepositoryItem>();
		const moreButton: IQuickInputButton = { iconClass: ThemeIcon.asClassName(Codicon.add), tooltip: localize('cloudProjects.repositories.showMore', "Show More Results") };
		let searchToken = 0;
		let updating = false;
		let currentQuery = '';
		let loaded: readonly ICloudProjectRepository[] = [];
		let nextPage: number | undefined;

		const show = (page: ICloudProjectRepositorySearchPage) => {
			nextPage = page.nextPage;
			picker.buttons = nextPage === undefined ? [] : [moreButton];
			picker.description = [note, page.incomplete || page.windowLimited ? localize('cloudProjects.repositories.search.partial', "Not every match is listed. Narrow the search to find the rest.") : undefined].filter(text => text).join(' ');
			const items = loaded.filter(repository => !exclude.has(repository.repositoryId) && (owner === undefined || getCloudProjectRepositoryOwner(repository.fullName) === owner)).map<IRepositoryItem>(repository => selected.get(repository.repositoryId) ?? { label: repository.fullName, repository });
			for (const item of selected.values()) {
				if (!items.some(candidate => candidate.repository.repositoryId === item.repository.repositoryId)) {
					items.unshift(item);
				}
			}
			updating = true;
			try {
				picker.items = items;
				picker.selectedItems = items.filter(item => selected.has(item.repository.repositoryId));
			} finally {
				updating = false;
			}
		};

		/** Reads the first page of a new search, or the page the service named next, which is added to what is listed. */
		const search = async (query: string, page?: number) => {
			const token = ++searchToken;
			picker.busy = true;
			try {
				const result = await this._management.searchRepositoryPage(query, page);
				if (token !== searchToken) {
					return;
				}
				currentQuery = query;
				loaded = page === undefined ? result.repositories : [...loaded, ...result.repositories.filter(repository => !loaded.some(existing => existing.repositoryId === repository.repositoryId))];
				show(result);
			} catch (error) {
				if (token === searchToken) {
					picker.items = [];
					picker.buttons = [];
					picker.description = describeCloudProjectRepositorySearchError(error) ?? (error instanceof Error ? error.message : String(error));
				}
			} finally {
				if (token === searchToken) {
					picker.busy = false;
				}
			}
		};

		return new Promise(resolve => {
			store.add(picker.onDidChangeValue(value => void search(value)));
			store.add(picker.onDidTriggerButton(() => {
				if (nextPage !== undefined) {
					void search(currentQuery, nextPage);
				}
			}));
			store.add(picker.onDidChangeSelection(items => {
				if (updating) {
					return;
				}
				// Selection reflects only the visible items, so apply it as a change to the retained selection.
				const visible = new Set(picker.items.map(item => (item as IRepositoryItem).repository.repositoryId));
				for (const id of visible) {
					selected.delete(id);
				}
				for (const item of items) {
					selected.set(item.repository.repositoryId, item);
				}
			}));
			store.add(picker.onDidAccept(() => {
				resolve([...selected.values()].map(item => item.repository));
				picker.hide();
			}));
			store.add(picker.onDidHide(() => {
				resolve(undefined);
				store.dispose();
			}));
			picker.show();
			void search('');
		});
	}
}

registerSingleton(ICloudProjectsActionsService, CloudProjectsActionsService, InstantiationType.Delayed);
