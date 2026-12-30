/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Disposable, DisposableStore } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { IDialogService } from '../../../../../platform/dialogs/common/dialogs.js';
import { InstantiationType, registerSingleton } from '../../../../../platform/instantiation/common/extensions.js';
import { createDecorator } from '../../../../../platform/instantiation/common/instantiation.js';
import { INotificationService } from '../../../../../platform/notification/common/notification.js';
import { IQuickInputService, IQuickPickItem } from '../../../../../platform/quickinput/common/quickInput.js';
import { ICloudProject, ICloudProjectRepository } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { getCloudProjectAutonomyOptions } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutonomy.js';
import { canEditCloudProjectRepositories, canRemoveCloudProjectRepository, CloudProjectRepositoryAddProblem, getCloudProjectRepositoryAddProblem } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsRepositoryRules.js';
import { cloudProjectIcon, CloudProjectAutonomy, getCloudProjectIconChoices, ICloudProjectsManagement } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsManagement.js';
import { ICloudProjectsWriteUi, runCloudProjectsWrite } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsWriteRunner.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { createCloudProjectsWriteUi } from './cloudProjectsWriteUi.js';

const MAX_PROJECT_NAME_LENGTH = 100;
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
}

interface IRepositoryItem extends IQuickPickItem {
	readonly repository: ICloudProjectRepository;
}

function validateName(name: string): string | undefined {
	const trimmed = name.trim();
	if (!trimmed) {
		return localize('cloudProjects.name.empty', "Enter a name for the project.");
	}
	if (trimmed.length > MAX_PROJECT_NAME_LENGTH) {
		return localize('cloudProjects.name.tooLong', "The name can be at most {0} characters long.", MAX_PROJECT_NAME_LENGTH);
	}
	return undefined;
}

class CloudProjectsActionsService extends Disposable implements ICloudProjectsActionsService {

	declare readonly _serviceBrand: undefined;

	private readonly _ui: ICloudProjectsWriteUi;

	constructor(
		@ICloudProjectsService private readonly cloudProjectsService: ICloudProjectsService,
		@IQuickInputService private readonly quickInputService: IQuickInputService,
		@IDialogService private readonly dialogService: IDialogService,
		@INotificationService private readonly notificationService: INotificationService,
	) {
		super();
		this._ui = createCloudProjectsWriteUi(this.dialogService, this.notificationService);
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
		const name = await this.quickInputService.input({
			title: localize('cloudProjects.create.title', "Create Project"),
			prompt: localize('cloudProjects.create.name', "Name of the project"),
			validateInput: async value => validateName(value) ?? null,
		});
		if (name === undefined) {
			return;
		}
		const repositories = await this._pickRepositories(localize('cloudProjects.create.repositories', "Select the repositories of the project"), new Set());
		if (!repositories?.length) {
			return;
		}
		const autonomy = await this.quickInputService.pick<IQuickPickItem & { value: CloudProjectAutonomy }>(getCloudProjectAutonomyOptions().map(option => ({ label: option.label, value: option.value as CloudProjectAutonomy })), { title: localize('cloudProjects.create.autonomy', "How Much Should the Coordinator Do on Its Own?"), placeHolder: localize('cloudProjects.create.autonomy.placeholder', "Select how independently the coordinator acts") });
		if (!autonomy) {
			return;
		}
		await this._write(localize('cloudProjects.create.label', "Creating the project"), commandId => this._management.createProject({
			commandId,
			name: name.trim(),
			repositoryIds: repositories.map(repository => repository.repositoryId),
			autonomy: autonomy.value,
		}));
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

	async deleteProject(project: ICloudProject): Promise<void> {
		if (!this._canWrite()) {
			return;
		}
		const { confirmed } = await this.dialogService.confirm({
			type: 'warning',
			message: localize('cloudProjects.delete.message', "Delete the project \"{0}\"?", project.name),
			detail: localize('cloudProjects.delete.detail', "Its coordinator and sessions are deleted with it. This can't be undone."),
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
		);
		if (!repositories?.length) {
			return;
		}
		const problem = getCloudProjectRepositoryAddProblem(current.repositories, repositories);
		if (problem) {
			this.notificationService.info(problem === CloudProjectRepositoryAddProblem.TooMany
				? localize('cloudProjects.addRepositories.tooMany', "A project can have at most 50 repositories.")
				: localize('cloudProjects.addRepositories.mixedOwners', "All repositories of a project must belong to the same GitHub owner."));
			return;
		}
		await this._write(localize('cloudProjects.addRepositories.label', "Adding the repositories"), commandId => this._management.addRepositories(project.projectId, repositories.map(repository => repository.repositoryId), commandId));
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
	private _pickRepositories(title: string, exclude: ReadonlySet<string>): Promise<readonly ICloudProjectRepository[] | undefined> {
		const store = new DisposableStore();
		const picker = store.add(this.quickInputService.createQuickPick<IRepositoryItem>({ useSeparators: false }));
		picker.title = title;
		picker.canSelectMany = true;
		picker.matchOnDescription = true;
		picker.placeholder = localize('cloudProjects.repositories.search', "Search for repositories");
		const selected = new Map<string, IRepositoryItem>();
		let searchToken = 0;
		let updating = false;

		const search = async (query: string) => {
			const token = ++searchToken;
			picker.busy = true;
			try {
				const found = await this._management.searchRepositories(query);
				if (token !== searchToken) {
					return;
				}
				const items = found.filter(repository => !exclude.has(repository.repositoryId)).map<IRepositoryItem>(repository => selected.get(repository.repositoryId) ?? { label: repository.fullName, repository });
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
			} catch (error) {
				if (token === searchToken) {
					picker.items = [];
					picker.description = error instanceof Error ? error.message : String(error);
				}
			} finally {
				if (token === searchToken) {
					picker.busy = false;
				}
			}
		};

		return new Promise(resolve => {
			store.add(picker.onDidChangeValue(value => void search(value)));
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
