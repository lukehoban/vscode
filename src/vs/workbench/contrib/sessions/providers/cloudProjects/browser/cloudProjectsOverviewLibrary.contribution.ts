/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { getActiveWindow } from '../../../../../../base/browser/dom.js';
import { alert } from '../../../../../../base/browser/ui/aria/aria.js';
import { IntervalTimer } from '../../../../../../base/common/async.js';
import { Codicon } from '../../../../../../base/common/codicons.js';
import { fromNow } from '../../../../../../base/common/date.js';
import { Disposable, DisposableStore, MutableDisposable } from '../../../../../../base/common/lifecycle.js';
import { ThemeIcon } from '../../../../../../base/common/themables.js';
import { localize } from '../../../../../../nls.js';
import { VSBuffer } from '../../../../../../base/common/buffer.js';
import { URI } from '../../../../../../base/common/uri.js';
import { IFileDialogService } from '../../../../../../platform/dialogs/common/dialogs.js';
import { IFileService } from '../../../../../../platform/files/common/files.js';
import { IOpenerService } from '../../../../../../platform/opener/common/opener.js';
import { IQuickInputService, IQuickPickItem, IQuickPickSeparator } from '../../../../../../platform/quickinput/common/quickInput.js';
import { IWorkbenchContribution, registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../common/contributions.js';
import { IEditorService } from '../../../../../services/editor/common/editorService.js';
import { ICloudProject } from '../common/cloudProjects.js';
import { CloudProjectsApiError } from '../common/cloudProjectsApiError.js';
import { sanitizeCloudProjectsText, sanitizeGitHubUrl } from '../common/cloudProjectsDataModels.js';
import { CloudProjectArtifactPresentation, ICloudProjectArtifact, ICloudProjectLink, ICloudProjectOutput, getCloudProjectArtifactTypeFromName } from '../common/cloudProjectsOverviewTypes.js';
import { CloudProjectCondition } from '../common/cloudProjectsModel.js';
import { CloudProjectsLibraryModel, CloudProjectsOverviewModel } from '../common/cloudProjectsOverviewModel.js';
import { ICloudProjectOverviewProvider } from '../common/cloudProjectsOverviewClient.js';
import { CloudProjectsListStatus, CloudProjectsPagedModel } from '../common/cloudProjectsPagedModel.js';
import { ICloudProjectsService } from './cloudProjectsService.js';

const OVERVIEW_SECTION_ID = 'cloudProjects.overview';
const LIBRARY_SECTION_ID = 'cloudProjects.library';

/** Polling reads only; the interval is long because the lists change slowly. */
const POLL_INTERVAL_MS = 30_000;
const MAX_LABEL_LENGTH = 200;

type Target =
	| { readonly kind: 'url'; readonly url: string }
	| { readonly kind: 'session'; readonly sessionId: string }
	| { readonly kind: 'artifact'; readonly artifact: ICloudProjectArtifact }
	| { readonly kind: 'retry' }
	| { readonly kind: 'more' };

interface ITargetItem extends IQuickPickItem {
	readonly id: string;
	readonly target?: Target;
}

type ListItem = ITargetItem | IQuickPickSeparator;

/** Text from the service or from agents is shown as one bounded line. */
function singleLine(value: string): string {
	const collapsed = value.replace(/\s+/gu, ' ').trim();
	return collapsed.length > MAX_LABEL_LENGTH ? `${collapsed.slice(0, MAX_LABEL_LENGTH)}…` : collapsed;
}

function relativeTime(value: string | undefined): string | undefined {
	const time = value ? Date.parse(value) : NaN;
	return Number.isNaN(time) ? undefined : fromNow(time, true);
}

function formatBytes(bytes: number): string {
	if (bytes < 1024) {
		return localize('cloudProjects.library.bytes', "{0} B", bytes);
	}
	return bytes < 1024 * 1024
		? localize('cloudProjects.library.kilobytes', "{0} KB", (bytes / 1024).toFixed(1))
		: localize('cloudProjects.library.megabytes', "{0} MB", (bytes / (1024 * 1024)).toFixed(1));
}

function statusMessage(status: CloudProjectsListStatus, loading: string, error: string): string | undefined {
	switch (status) {
		case CloudProjectsListStatus.Loading: return loading;
		case CloudProjectsListStatus.SignedOut: return localize('cloudProjects.signedOut', "Sign in to GitHub to see this project.");
		case CloudProjectsListStatus.Unavailable: return localize('cloudProjects.unavailable', "Library unavailable. Try again in a moment.");
		case CloudProjectsListStatus.NoAccess: return localize('cloudProjects.noAccess', "You don't have access to this project.");
		case CloudProjectsListStatus.NotFound: return localize('cloudProjects.notFound', "This project no longer exists.");
		case CloudProjectsListStatus.Error: return error;
		default: return undefined;
	}
}

function linkedItemLabel(link: ICloudProjectLink): string {
	const reference = link.number !== undefined ? `#${link.number}` : undefined;
	const text = [reference, link.title && singleLine(link.title)].filter(Boolean).join(' ');
	return text || link.url;
}

/** Appends the load-more entry, or the retry entry when the last attempt failed. */
function pushMore(items: ListItem[], model: CloudProjectsPagedModel<unknown>): void {
	if (model.loadingMore) {
		items.push({ id: 'loading-more', label: localize('cloudProjects.loadingMore', "Loading…"), iconClass: ThemeIcon.asClassName(ThemeIcon.modify(Codicon.loading, 'spin')), alwaysShow: true });
	} else if (model.hasMore) {
		items.push({
			id: 'more',
			label: model.loadMoreFailed ? localize('cloudProjects.retryMore', "Couldn't Load More. Retry") : localize('cloudProjects.loadMore', "Load More"),
			iconClass: ThemeIcon.asClassName(Codicon.chevronDown),
			alwaysShow: true,
			target: { kind: 'more' },
		});
	}
}

function pushState(items: ListItem[], model: CloudProjectsPagedModel<unknown>, loading: string, error: string, empty: string): boolean {
	const message = statusMessage(model.status, loading, error);
	if (message) {
		items.push({ id: 'status', label: message, alwaysShow: true, iconClass: ThemeIcon.asClassName(model.status === CloudProjectsListStatus.Loading ? ThemeIcon.modify(Codicon.loading, 'spin') : Codicon.info) });
		if (model.status === CloudProjectsListStatus.Error || model.status === CloudProjectsListStatus.Unavailable || model.status === CloudProjectsListStatus.SignedOut) {
			items.push({ id: 'retry', label: localize('cloudProjects.retry', "Retry"), iconClass: ThemeIcon.asClassName(Codicon.refresh), alwaysShow: true, target: { kind: 'retry' } });
		}
		return true;
	}
	if (model.items.length === 0) {
		items.push({ id: 'empty', label: empty, alwaysShow: true });
		return true;
	}
	return false;
}

/**
 * Presents the Overview and Library sections of a project. Opening a section only reads data; while it is open
 * the first page is read again on an interval, and nothing here resumes a sandbox.
 */
class CloudProjectsOverviewLibraryContribution extends Disposable implements IWorkbenchContribution {

	static readonly ID = 'workbench.contrib.cloudProjectsOverviewLibrary';

	private readonly _registration = this._register(new MutableDisposable<DisposableStore>());

	constructor(
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IEditorService private readonly _editorService: IEditorService,
		@IFileDialogService private readonly _fileDialogService: IFileDialogService,
		@IFileService private readonly _fileService: IFileService,
		@IQuickInputService private readonly _quickInputService: IQuickInputService,
		@IOpenerService private readonly _openerService: IOpenerService,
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
			id: OVERVIEW_SECTION_ID, label: localize('cloudProjects.overview', "Overview"), icon: Codicon.home, order: 0,
			open: project => this._present(project, localize('cloudProjects.overview.title', "Overview of {0}", project.name),
				provider => new CloudProjectsOverviewModel(provider, project), model => this._overviewItems(model)),
		}));
		store.add(this._cloudProjectsService.registerSection({
			id: LIBRARY_SECTION_ID, label: localize('cloudProjects.library', "Library"), icon: Codicon.library, order: 30,
			open: project => this._present(project, localize('cloudProjects.library.title', "Library of {0}", project.name),
				provider => new CloudProjectsLibraryModel(provider, project), model => this._libraryItems(model)),
		}));
	}

	private _present<M extends CloudProjectsPagedModel<unknown>>(project: ICloudProject, title: string, createModel: (provider: ICloudProjectOverviewProvider) => M, buildItems: (model: M) => ListItem[]): void {
		const store = new DisposableStore();
		const model = store.add(createModel(this._cloudProjectsService.overview));
		const quickPick = store.add(this._quickInputService.createQuickPick<ITargetItem>({ useSeparators: true }));
		quickPick.title = title;
		quickPick.placeholder = title;
		quickPick.ignoreFocusOut = true;
		quickPick.matchOnDescription = false;

		let lastStatus: CloudProjectsListStatus | undefined;
		const render = () => {
			const activeId = quickPick.activeItems[0]?.id;
			const items = buildItems(model);
			quickPick.items = items;
			const active = items.find((item): item is ITargetItem => item.type !== 'separator' && item.id === activeId);
			if (active) {
				quickPick.activeItems = [active];
			}
			if (model.status !== lastStatus) {
				lastStatus = model.status;
				const message = statusMessage(model.status, localize('cloudProjects.loadingAnnouncement', "Loading."), localize('cloudProjects.errorAnnouncement', "Couldn't load. Retry is available."));
				if (message) {
					alert(message);
				}
			}
			quickPick.busy = model.status === CloudProjectsListStatus.Loading || model.loadingMore;
		};
		store.add(model.onDidChange(render));

		const poll = store.add(new IntervalTimer());
		poll.cancelAndSet(() => {
			if (!getActiveWindow().document.hidden) {
				void model.poll();
			}
		}, POLL_INTERVAL_MS);

		store.add(quickPick.onDidAccept(() => {
			const target = quickPick.selectedItems[0]?.target;
			if (target) {
				void this._activate(project, model, target);
			}
		}));
		store.add(quickPick.onDidHide(() => store.dispose()));

		render();
		quickPick.show();
		void model.refresh();
	}

	private async _activate(project: ICloudProject, model: CloudProjectsPagedModel<unknown>, target: Target): Promise<void> {
		switch (target.kind) {
			case 'retry':
				await model.refresh();
				return;
			case 'more':
				await model.loadMore();
				return;
			case 'url': {
				// The address was checked when it was read; it is checked again so only GitHub is ever opened.
				const url = sanitizeGitHubUrl(target.url);
				if (url) {
					await this._openerService.open(url, { openExternal: true });
				}
				return;
			}
			case 'artifact':
				await this._openArtifact(target.artifact);
				return;
			case 'session':
				// Opening shows the conversation only; the sandbox starts when the user sends input.
				this._cloudProjectsService.requestOpenSession({ project, sessionId: target.sessionId });
				return;
		}
	}

	//#region Overview

	private _overviewItems(model: CloudProjectsOverviewModel): ListItem[] {
		const items: ListItem[] = [];
		switch (model.condition) {
			case CloudProjectCondition.Stopped:
				items.push({ id: 'condition', label: localize('cloudProjects.overview.stopped', "This project is stopped. Resume it to start new work."), iconClass: ThemeIcon.asClassName(Codicon.debugStop), alwaysShow: true });
				break;
			case CloudProjectCondition.CoordinatorPending:
				items.push({ id: 'condition', label: localize('cloudProjects.overview.coordinatorPending', "The coordinator has not started yet. Activity appears once it does."), iconClass: ThemeIcon.asClassName(Codicon.clock), alwaysShow: true });
				break;
		}
		if (model.capacity?.concurrentWorkers.atCapacity) {
			items.push({ id: 'capacity', label: localize('cloudProjects.overview.atCapacity', "At capacity. New workers wait for a running one to finish."), iconClass: ThemeIcon.asClassName(Codicon.warning), alwaysShow: true });
		}
		if (model.needsYou) {
			items.push({ id: 'needsYou', label: localize('cloudProjects.overview.needsYou', "{0} waiting for you in the inbox", model.needsYou), iconClass: ThemeIcon.asClassName(Codicon.bell), alwaysShow: true });
		}
		if (pushState(items, model, localize('cloudProjects.overview.loading', "Loading activity…"), localize('cloudProjects.overview.error', "Couldn't load activity."), localize('cloudProjects.overview.empty', "No activity yet."))) {
			return items;
		}
		const links = model.linkedItems;
		if (links.length) {
			items.push({ type: 'separator', label: localize('cloudProjects.overview.linked', "Linked Issues and Pull Requests") });
			for (const link of links) {
				const isPullRequest = link.kind === 'pullRequest';
				items.push({
					id: `link:${link.url}`,
					label: linkedItemLabel(link),
					description: link.repository && singleLine(link.repository),
					iconClass: ThemeIcon.asClassName(isPullRequest ? Codicon.gitPullRequest : Codicon.issues),
					ariaLabel: isPullRequest
						? localize('cloudProjects.overview.pullRequestAria', "Pull request {0}. Opens on GitHub.", linkedItemLabel(link))
						: localize('cloudProjects.overview.issueAria', "Issue {0}. Opens on GitHub.", linkedItemLabel(link)),
					target: { kind: 'url', url: link.url },
				});
			}
		}
		items.push({ type: 'separator', label: localize('cloudProjects.overview.activity', "Recent Activity") });
		for (const row of model.items) {
			items.push(this._activityItem(row));
		}
		pushMore(items, model);
		return items;
	}

	private _activityItem(row: ICloudProjectOutput): ITargetItem {
		const text = singleLine(row.text) || localize('cloudProjects.overview.untitled', "Activity");
		const time = relativeTime(row.createdAt);
		return {
			id: `activity:${row.id}`,
			label: text,
			description: time,
			ariaLabel: time ? localize('cloudProjects.overview.activityAria', "{0}, {1}", text, time) : text,
			target: row.sessionId ? { kind: 'session', sessionId: row.sessionId } : undefined,
		};
	}

	//#endregion

	//#region Library

	private _libraryItems(model: CloudProjectsLibraryModel): ListItem[] {
		const items: ListItem[] = [];
		if (pushState(items, model, localize('cloudProjects.library.loading', "Loading library…"), localize('cloudProjects.library.error', "Couldn't load the library."), localize('cloudProjects.library.empty', "Nothing in the library yet."))) {
			return items;
		}
		for (const item of model.items) {
			items.push(this._libraryItem(item));
		}
		pushMore(items, model);
		return items;
	}

	private _libraryItem(item: ICloudProjectArtifact): ITargetItem {
		// The name and tag are untrusted: shown cleaned and on one line, while the request keeps the values as they are.
		const label = singleLine(sanitizeCloudProjectsText(item.name)) || localize('cloudProjects.library.unnamed', "Unnamed file");
		const kind = getCloudProjectArtifactTypeFromName(item.name);
		if (item.state === 'missing') {
			const reason = item.reason ? singleLine(item.reason) : undefined;
			const description = reason ? localize('cloudProjects.library.notSavedReason', "Not saved · {0}", reason) : localize('cloudProjects.library.notSaved', "Not saved");
			return { id: `missing:${item.name}`, label, description, iconClass: ThemeIcon.asClassName(Codicon.warning), ariaLabel: localize('cloudProjects.library.missingAria', "{0}, {1}", label, description) };
		}
		const details = [kind, item.size !== undefined ? formatBytes(item.size) : undefined, relativeTime(item.updatedAt ?? item.createdAt)].filter((part): part is string => !!part);
		return {
			id: `artifact:${item.tag}/${item.name}`,
			label,
			description: details.join(' · '),
			iconClass: ThemeIcon.asClassName(Codicon.package),
			ariaLabel: localize('cloudProjects.library.itemAria', "{0}, {1}. Opens or saves the file.", label, details.join(', ')),
			target: { kind: 'artifact', artifact: item },
		};
	}

	/**
	 * Text and Markdown open as plain text, HTML as its source, and images are saved and then opened. Nothing is rendered
	 * from the artifact itself, and SVG or any unrecognized type is only saved.
	 */
	private async _openArtifact(artifact: ICloudProjectArtifact): Promise<void> {
		try {
			const content = await this._cloudProjectsService.overview.downloadArtifact(artifact);
			if (content.text !== undefined) {
				const languageId = content.presentation === CloudProjectArtifactPresentation.Markdown ? 'markdown' : content.presentation === CloudProjectArtifactPresentation.HtmlSource ? 'html' : 'plaintext';
				await this._editorService.openEditor({ resource: undefined, contents: content.text, languageId, options: { pinned: true } });
				return;
			}
			const target = await this._fileDialogService.showSaveDialog({ title: localize('cloudProjects.library.save', "Save Artifact"), defaultUri: URI.file(artifact.name.replace(/[\\/]/gu, '_')) });
			if (!target) {
				return;
			}
			await this._fileService.writeFile(target, VSBuffer.wrap(content.bytes));
			if (content.presentation === CloudProjectArtifactPresentation.Image) {
				await this._editorService.openEditor({ resource: target });
			}
		} catch (error) {
			// Only messages written here are shown; service text is not.
			alert(error instanceof CloudProjectsApiError && error.code === 'content_too_large'
				? localize('cloudProjects.library.tooLarge', "This file is too large to open here.")
				: error instanceof CloudProjectsApiError && error.code === 'artifact_changed'
					? localize('cloudProjects.library.changedAnnouncement', "This file changed. Refresh and try again.")
					: localize('cloudProjects.library.openFailed', "Couldn't open the file."));
		}
	}

	//#endregion
}

registerWorkbenchContribution2(CloudProjectsOverviewLibraryContribution.ID, CloudProjectsOverviewLibraryContribution, WorkbenchPhase.AfterRestored);
