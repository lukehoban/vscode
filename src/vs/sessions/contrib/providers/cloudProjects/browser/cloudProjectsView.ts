/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import './media/cloudProjects.css';
import * as dom from '../../../../../base/browser/dom.js';
import { RunOnceScheduler } from '../../../../../base/common/async.js';
import { Event } from '../../../../../base/common/event.js';
import { IListVirtualDelegate } from '../../../../../base/browser/ui/list/list.js';
import { ActionBar } from '../../../../../base/browser/ui/actionbar/actionbar.js';
import { createInstantHoverDelegate } from '../../../../../base/browser/ui/hover/hoverDelegateFactory.js';
import { IAsyncDataSource, ITreeContextMenuEvent, ITreeNode, ITreeRenderer } from '../../../../../base/browser/ui/tree/tree.js';
import { IAction, toAction, Separator } from '../../../../../base/common/actions.js';
import { CloudProjectsPolling } from './cloudProjectsPolling.js';
import { guardModalBackdropAfterOpen } from './cloudProjectViewUtils.js';
import { FuzzyScore } from '../../../../../base/common/filters.js';
import { ThemeIcon } from '../../../../../base/common/themables.js';
import { Codicon } from '../../../../../base/common/codicons.js';
import { DisposableStore, IDisposable, MutableDisposable } from '../../../../../base/common/lifecycle.js';
import { autorun, runOnChange } from '../../../../../base/common/observable.js';
import { isEqual } from '../../../../../base/common/resources.js';
import { localize } from '../../../../../nls.js';
import { IConfigurationService } from '../../../../../platform/configuration/common/configuration.js';
import { IContextKeyService } from '../../../../../platform/contextkey/common/contextkey.js';
import { IContextMenuService } from '../../../../../platform/contextview/browser/contextView.js';
import { IHoverService } from '../../../../../platform/hover/browser/hover.js';
import { IInstantiationService } from '../../../../../platform/instantiation/common/instantiation.js';
import { IKeybindingService } from '../../../../../platform/keybinding/common/keybinding.js';
import { WorkbenchAsyncDataTree } from '../../../../../platform/list/browser/listService.js';
import { observableConfigValue } from '../../../../../platform/observable/common/platformObservableUtils.js';
import { IOpenerService } from '../../../../../platform/opener/common/opener.js';
import { IThemeService } from '../../../../../platform/theme/common/themeService.js';
import { IViewPaneOptions, ViewPane } from '../../../../../workbench/browser/parts/views/viewPane.js';
import { IViewDescriptorService } from '../../../../../workbench/common/views.js';
import { ISessionsService } from '../../../../../workbench/contrib/sessions/browser/sessionsService.js';
import { CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING } from '../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { getRecentCloudProjects, ICloudProjectsPinState, sortCloudProjectsForFlatList, sortPinnedCloudProjectsFirst } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsPins.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { canRemoveCloudProjectRepository, ICloudProjectWorkerSession } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsManagement.js';
import { cloudProjectIcon, ICloudProjectIcon, sanitizeCloudProjectColor } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAppearance.js';
import { renderCloudProjectIcon } from './cloudProjectIcons.js';
import { CloudProjectRowActionId, describeCloudProjectInboxCount, describeCloudProjectRowAction, joinCloudProjectAriaLabel } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAccessibility.js';
import { describeCloudProjectWorkerStatus } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsWorkersPresentation.js';
import { CloudProjectCondition, getCloudProjectActionAvailability, getCloudProjectCondition, describeCloudProjectsRefusal, shouldOpenCloudProjectsTreeElement } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsModel.js';
import { getCloudProjectsTreeSelection, ICloudProjectPage } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsPages.js';
import { EditorInput } from '../../../../../workbench/common/editor/editorInput.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';
import { getCloudProjectsCoordinatorResource } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsChat.js';
import { CloudProjectPageEditorInput } from './cloudProjectPageEditor.js';
import { CloudProjectSettingsEditorInput } from './cloudProjectSettingsEditorInput.js';
import { ICloudProjectsInboxCountsService } from './cloudProjectsInboxCounts.js';
import { ICloudProjectsPagesService } from './cloudProjectsPages.js';
import { ICloudProjectsActionsService } from './cloudProjectsActionsService.js';

/** The sidebar container that holds the projects and the Sessions list. */
export const CLOUD_PROJECTS_SESSIONS_CONTAINER_ID = 'agentic.workbench.view.sessionsContainer';
export const CLOUD_PROJECTS_VIEW_ID = 'sessions.cloudProjects.view';
const POLL_INTERVAL_MS = 30_000;
/** The section whose open handler the Inbox row uses; the Inbox contribution registers it. The row itself shows the count. */
export const CLOUD_PROJECTS_INBOX_SECTION_ID = 'inbox';
export const CLOUD_PROJECTS_SETTINGS_SECTION_ID = 'settings';

const ROOT = Symbol('root');
type Root = typeof ROOT;

interface IMessageElement {
	readonly type: 'message';
	readonly id: string;
	readonly text: string;
	readonly icon?: ThemeIcon;
	/** Small text beside the message, such as the status and code of a refusal. */
	readonly detail?: string;
	readonly action?: { readonly id?: CloudProjectRowActionId; readonly label: string; readonly run: () => void };
}

interface IGroupElement {
	readonly type: 'group';
	readonly id: string;
	readonly label: string;
	readonly shared: boolean;
}

interface IProjectElement {
	readonly type: 'project';
	readonly id: string;
	readonly project: ICloudProject;
	readonly shared: boolean;
	/** Set when the row stands for the whole project and has no rows below it. */
	readonly flat?: { readonly pinned: boolean; readonly inboxCount: number | undefined };
}

interface IInboxElement {
	readonly type: 'inbox';
	readonly id: string;
	readonly project: ICloudProject;
	readonly count: number | undefined;
}

interface ISectionElement {
	readonly type: 'section';
	readonly id: string;
	readonly project: ICloudProject;
	readonly sectionId: string;
	readonly label: string;
	readonly icon: ThemeIcon;
}

interface ISessionsElement {
	readonly type: 'sessions';
	readonly id: string;
	readonly project: ICloudProject;
	readonly workers: readonly ICloudProjectWorkerSession[];
	readonly unavailable: boolean;
	readonly partial?: boolean;
}

interface IWorkerElement {
	readonly type: 'worker';
	readonly id: string;
	readonly project: ICloudProject;
	readonly worker: ICloudProjectWorkerSession;
}

export type CloudProjectsTreeElement = IMessageElement | IGroupElement | IProjectElement | IInboxElement | ISectionElement | ISessionsElement | IWorkerElement;

class CloudProjectsDelegate implements IListVirtualDelegate<CloudProjectsTreeElement> {
	getHeight(): number {
		return 22;
	}

	getTemplateId(): string {
		return CloudProjectsRenderer.ID;
	}
}

interface ITemplateData {
	readonly icon: HTMLElement;
	readonly label: HTMLElement;
	readonly description: HTMLElement;
	readonly badge: HTMLElement;
	readonly toolbar: ActionBar;
	readonly action: HTMLElement;
	readonly disposables: IDisposable;
}

class CloudProjectsRenderer implements ITreeRenderer<CloudProjectsTreeElement, FuzzyScore, ITemplateData> {

	static readonly ID = 'cloudProjects';
	readonly templateId = CloudProjectsRenderer.ID;

	constructor(private readonly hoverService: IHoverService, private readonly openSettings: (project: ICloudProject) => void) { }

	renderTemplate(container: HTMLElement): ITemplateData {
		const row = dom.append(container, dom.$('.cloud-projects-row'));
		const badge = dom.$('.badge');
		const disposables = new DisposableStore();
		disposables.add(this.hoverService.setupDelayedHover(badge, () => ({ content: badge.classList.contains('clickable') ? localize('cloudProjects.openInbox', "Open Inbox") : '' })));
		return {
			icon: dom.append(row, dom.$('.icon')),
			label: dom.append(row, dom.$('.label')),
			description: dom.append(row, dom.$('.description')),
			badge: dom.append(row, badge),
			toolbar: disposables.add(new ActionBar(row, { hoverDelegate: disposables.add(createInstantHoverDelegate()) })),
			action: dom.append(row, dom.$('a.action', { role: 'button', tabIndex: -1 })),
			disposables,
		};
	}

	renderElement(node: ITreeNode<CloudProjectsTreeElement, FuzzyScore>, _index: number, template: ITemplateData): void {
		const element = node.element;
		const presentation = getPresentation(element);
		renderCloudProjectIcon(template.icon, presentation.icon);
		template.icon.style.color = presentation.color ?? '';
		// Text from the service is untrusted, so it is only ever set as text.
		template.label.textContent = presentation.label;
		template.description.textContent = presentation.description ?? '';
		template.badge.textContent = presentation.badge ?? '';
		template.badge.style.display = presentation.badge ? '' : 'none';
		template.badge.classList.toggle('clickable', element.type === 'project');
		template.toolbar.clear();
		if (element.type === 'project' && element.flat) {
			template.toolbar.push(toAction({
				id: 'cloudProjects.row.settings',
				label: localize('cloudProjects.action.settings', "Project Settings"),
				class: ThemeIcon.asClassName(Codicon.settingsGear),
				run: () => this.openSettings(element.project),
			}), { icon: true, label: false });
		}
		template.action.textContent = element.type === 'message' ? element.action?.label ?? '' : '';
		template.action.style.display = element.type === 'message' && element.action ? '' : 'none';
		template.label.classList.toggle('dimmed', presentation.dimmed === true);
	}

	disposeTemplate(template: ITemplateData): void {
		template.disposables.dispose();
	}
}

interface IPresentation {
	readonly icon: ThemeIcon | ICloudProjectIcon;
	readonly label: string;
	readonly description?: string;
	readonly badge?: string;
	readonly color?: string;
	readonly dimmed?: boolean;
	readonly ariaLabel?: string;
}

function getPresentation(element: CloudProjectsTreeElement): IPresentation {
	switch (element.type) {
		case 'message':
			return { icon: element.icon ?? Codicon.info, label: element.text, description: element.detail, dimmed: true, ariaLabel: joinCloudProjectAriaLabel(joinCloudProjectAriaLabel(element.text, element.detail), describeCloudProjectRowAction(element.action?.id)) };
		case 'group':
			return { icon: element.shared ? Codicon.organization : Codicon.folderLibrary, label: element.label };
		case 'project': {
			const stopped = getCloudProjectCondition(element.project) === CloudProjectCondition.Stopped ? localize('cloudProjects.stopped', "Stopped") : undefined;
			const shared = element.flat && element.shared ? localize('cloudProjects.shared', "Shared") : undefined;
			const count = element.flat?.inboxCount;
			return {
				icon: cloudProjectIcon(element.project.icon),
				color: sanitizeCloudProjectColor(element.project.color),
				label: element.project.name,
				description: stopped ?? shared,
				badge: count ? String(count) : undefined,
				dimmed: !!stopped,
				ariaLabel: joinCloudProjectAriaLabel(element.project.name, element.flat?.pinned ? localize('cloudProjects.pinned', "Pinned") : undefined, stopped, shared, describeCloudProjectInboxCount(count)),
			};
		}
		case 'inbox':
			return { icon: Codicon.inbox, label: localize('cloudProjects.inbox', "Inbox"), badge: element.count ? String(element.count) : undefined, ariaLabel: joinCloudProjectAriaLabel(localize('cloudProjects.inbox', "Inbox"), describeCloudProjectInboxCount(element.count)) };
		case 'section':
			return { icon: element.icon, label: element.label };
		case 'sessions':
			return { icon: Codicon.commentDiscussion, label: localize('cloudProjects.sessions', "Sessions") };
		case 'worker':
			return { icon: Codicon.comment, label: element.worker.title, description: describeCloudProjectWorkerStatus(element.worker), ariaLabel: joinCloudProjectAriaLabel(element.worker.title, describeCloudProjectWorkerStatus(element.worker)) };
	}
}

/** What the list shows while it has one row per project. */
interface IFlatList {
	readonly enabled: boolean;
	/** The recently opened projects when the list was shown, so that a row doesn't move away when it is clicked. */
	readonly recent: readonly string[];
	readonly inboxCounts: ReadonlyMap<string, number>;
}

class CloudProjectsDataSource implements IAsyncDataSource<Root, CloudProjectsTreeElement> {

	constructor(
		private readonly service: ICloudProjectsService,
		private readonly retry: () => void,
		private readonly createProject: () => void,
		private readonly getPins: () => ICloudProjectsPinState,
		private readonly flat: IFlatList,
	) { }

	hasChildren(element: Root | CloudProjectsTreeElement): boolean {
		return element === ROOT || element.type === 'group' || element.type === 'project' && !element.flat || element.type === 'sessions';
	}

	async getChildren(element: Root | CloudProjectsTreeElement): Promise<CloudProjectsTreeElement[]> {
		if (element === ROOT) {
			return this._getRootChildren();
		}
		switch (element.type) {
			case 'group': {
				const state = this.service.model.state;
				if (state.kind !== 'ready') {
					return [];
				}
				if (element.shared) {
					const projects = state.shared.map<IProjectElement>(project => ({ type: 'project', id: `shared/${project.projectId}`, project, shared: true }));
					return [...projects, ...this._getSharedMessages(state)];
				}
				if (element.id === 'recent') {
					return getRecentCloudProjects(state.projects, this.getPins().recent).map<IProjectElement>(project => ({ type: 'project', id: `recent/${project.projectId}`, project, shared: false }));
				}
				return sortPinnedCloudProjectsFirst(state.projects, this.getPins().pinned).map<IProjectElement>(project => ({ type: 'project', id: `mine/${project.projectId}`, project, shared: false }));
			}
			case 'project': {
				const details = await this.service.model.getDetails(element.project);
				const id = element.id;
				const sections = this.service.sections.filter(section => section.id !== CLOUD_PROJECTS_INBOX_SECTION_ID)
					.map<ISectionElement>(section => ({ type: 'section', id: `${id}/section/${section.id}`, project: element.project, sectionId: section.id, label: section.label, icon: section.icon }));
				return [
					{ type: 'inbox', id: `${id}/inbox`, project: element.project, count: details.inboxCount },
					...sections,
					{ type: 'sessions', id: `${id}/sessions`, project: element.project, workers: details.workers, unavailable: details.workersUnavailable, partial: details.workersPartial },
				];
			}
			case 'sessions': {
				if (element.unavailable) {
					return [{ type: 'message', id: `${element.id}/unavailable`, icon: Codicon.warning, text: localize('cloudProjects.sessionsUnavailable', "Sessions couldn't be loaded.") }];
				}
				if (!element.project.coordinator?.sessionId) {
					return [{ type: 'message', id: `${element.id}/pending`, text: localize('cloudProjects.coordinatorPending', "The coordinator hasn't been created yet.") }];
				}
				if (!element.workers.length) {
					return [{ type: 'message', id: `${element.id}/none`, text: localize('cloudProjects.noSessions', "No sessions yet.") }];
				}
				const workers = element.workers.map<IWorkerElement | IMessageElement>(worker => ({ type: 'worker', id: `${element.id}/${worker.sessionId}`, project: element.project, worker }));
				return element.partial ? [...workers, { type: 'message', id: `${element.id}/partial`, icon: Codicon.warning, text: localize('cloudProjects.sessionsPartial', "Only part of the sessions could be loaded.") }] : workers;
			}
			default:
				return [];
		}
	}

	private _getSharedMessages(state: { readonly sharedUnavailable: boolean; readonly sharedTruncated: boolean }): IMessageElement[] {
		if (state.sharedUnavailable) {
			return [{ type: 'message', id: 'shared/unavailable', icon: Codicon.warning, text: localize('cloudProjects.sharedUnavailable', "Shared projects couldn't be loaded."), action: { id: 'retry', label: localize('cloudProjects.retry', "Retry"), run: this.retry } }];
		}
		return state.sharedTruncated ? [{ type: 'message', id: 'shared/truncated', icon: Codicon.info, text: localize('cloudProjects.sharedTruncated', "Some projects shared with you may not be listed. Links to them still open.") }] : [];
	}

	private _getFlatProjects(state: { readonly projects: readonly ICloudProject[]; readonly shared: readonly ICloudProject[] }): IProjectElement[] {
		const { pinned } = this.getPins();
		const { recent, inboxCounts } = this.flat;
		return [
			...sortCloudProjectsForFlatList(state.projects, { pinned, recent }).map<IProjectElement>(project => ({
				type: 'project', id: `flat/${project.projectId}`, project, shared: false, flat: { pinned: pinned.includes(project.projectId), inboxCount: inboxCounts.get(project.projectId) },
			})),
			...state.shared.map<IProjectElement>(project => ({ type: 'project', id: `flat/shared/${project.projectId}`, project, shared: true, flat: { pinned: false, inboxCount: undefined } })),
		];
	}

	private _getRootChildren(): CloudProjectsTreeElement[] {
		const retryAction = { id: 'retry' as const, label: localize('cloudProjects.retry', "Retry"), run: this.retry };
		const state = this.service.model.state;
		switch (state.kind) {
			case 'loading':
				return [{ type: 'message', id: 'loading', icon: ThemeIcon.modify(Codicon.loading, 'spin'), text: localize('cloudProjects.loading', "Loading projects…") }];
			case 'signedOut':
				return [{ type: 'message', id: 'signedOut', icon: Codicon.account, text: localize('cloudProjects.signedOut', "Sign in to GitHub in VS Code to use Cloud Projects."), action: retryAction }];
			case 'reauthorize':
				return [{ type: 'message', id: 'reauthorize', icon: Codicon.lock, text: localize('cloudProjects.reauthorize', "Your GitHub authorization for Cloud Projects must be renewed. Sign in again, then retry."), action: retryAction }];
			case 'notAuthorized': {
				const refusal = describeCloudProjectsRefusal(state);
				return [{ type: 'message', id: 'notAuthorized', icon: Codicon.lock, text: refusal.text, detail: refusal.detail, action: retryAction }];
			}
			case 'error':
				return [{ type: 'message', id: 'error', icon: Codicon.error, text: state.message, action: retryAction }];
			case 'ready': {
				const elements: CloudProjectsTreeElement[] = [];
				if (this.flat.enabled && state.projects.length) {
					return [...this._getFlatProjects(state), ...this._getSharedMessages(state)];
				}
				if (state.projects.length) {
					if (getRecentCloudProjects(state.projects, this.getPins().recent).length) {
						elements.push({ type: 'group', id: 'recent', label: localize('cloudProjects.recent', "Recent"), shared: false });
					}
					elements.push({ type: 'group', id: 'mine', label: localize('cloudProjects.myProjects', "My Projects"), shared: false });
				} else {
					elements.push({
						type: 'message', id: 'empty', text: localize('cloudProjects.empty', "You don't have any projects yet."),
						action: state.writable ? { id: 'createProject', label: localize('cloudProjects.create', "Create Project"), run: this.createProject } : undefined,
					});
				}
				if (this.flat.enabled) {
					return [...elements, ...this._getFlatProjects(state), ...this._getSharedMessages(state)];
				}
				if (state.shared.length || state.sharedUnavailable || state.sharedTruncated) {
					elements.push({ type: 'group', id: 'shared', label: localize('cloudProjects.sharedWithMe', "Shared with Me"), shared: true });
				}
				return elements;
			}
		}
	}
}

function getPage(editor: EditorInput | undefined): ICloudProjectPage | undefined {
	return editor instanceof CloudProjectPageEditorInput || editor instanceof CloudProjectSettingsEditorInput ? editor : undefined;
}

/** Lists the user's projects, the projects shared with them, and for each project its inbox and worker sessions. */
export class CloudProjectsViewPane extends ViewPane {

	private _tree: WorkbenchAsyncDataTree<Root, CloudProjectsTreeElement, FuzzyScore> | undefined;
	private readonly _poll = this._register(new MutableDisposable());
	private readonly _backdropGuard = this._register(new MutableDisposable());
	private _loaded = false;
	/** Whether the row of the page in front was selected; a later selection by the user is then kept. */
	private _activePageRevealed = false;
	private _recentProjects: readonly string[] = [];

	constructor(
		options: IViewPaneOptions,
		@IKeybindingService keybindingService: IKeybindingService,
		@IContextMenuService contextMenuService: IContextMenuService,
		@IConfigurationService configurationService: IConfigurationService,
		@IContextKeyService contextKeyService: IContextKeyService,
		@IViewDescriptorService viewDescriptorService: IViewDescriptorService,
		@IInstantiationService instantiationService: IInstantiationService,
		@IOpenerService openerService: IOpenerService,
		@IThemeService themeService: IThemeService,
		@IHoverService hoverService: IHoverService,
		@ICloudProjectsService private readonly cloudProjectsService: ICloudProjectsService,
		@ICloudProjectsActionsService private readonly actionsService: ICloudProjectsActionsService,
		@IEditorService private readonly editorService: IEditorService,
		@ISessionsService private readonly sessionsService: ISessionsService,
		@ICloudProjectsPagesService private readonly pagesService: ICloudProjectsPagesService,
		@ICloudProjectsInboxCountsService private readonly inboxCountsService: ICloudProjectsInboxCountsService,
	) {
		super(options, keybindingService, contextMenuService, configurationService, contextKeyService, viewDescriptorService, instantiationService, openerService, themeService, hoverService);
	}

	private get _isFlat(): boolean {
		return this.configurationService.getValue<boolean>(CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING);
	}

	protected override renderBody(container: HTMLElement): void {
		super.renderBody(container);
		container.classList.add('cloud-projects-view');
		const treeContainer = dom.append(container, dom.$('.tree-container'));

		const tree = this._tree = this._register(this.instantiationService.createInstance(
			WorkbenchAsyncDataTree<Root, CloudProjectsTreeElement, FuzzyScore>,
			'CloudProjects',
			treeContainer,
			new CloudProjectsDelegate(),
			[new CloudProjectsRenderer(this.hoverService, project => this._openSection(project, CLOUD_PROJECTS_SETTINGS_SECTION_ID))],
			new CloudProjectsDataSource(this.cloudProjectsService, () => void this.refresh(true), () => void this.actionsService.createProject(), () => this.actionsService.getPinState(), this._createFlatList()),
			{
				identityProvider: { getId: element => element.id },
				accessibilityProvider: {
					getAriaLabel: element => { const presentation = getPresentation(element); return presentation.ariaLabel ?? presentation.label; },
					getWidgetAriaLabel: () => localize('cloudProjects.treeAriaLabel', "Cloud Projects"),
				},
				keyboardNavigationLabelProvider: { getKeyboardNavigationLabel: element => getPresentation(element).label },
			},
		));

		this._register(tree.onDidOpen(e => e.element && shouldOpenCloudProjectsTreeElement(e.element.type, e.browserEvent?.type) && this._open(e.element, e.browserEvent)));
		this._register(tree.onContextMenu(e => this._showContextMenu(e)));
		this._recentProjects = this.actionsService.getPinState().recent;
		void tree.setInput(ROOT);
		// Rows come and go as projects load, expand and collapse, so the row of the page may only show up later.
		const followRows = this._register(new RunOnceScheduler(() => this._revealActivePage(true), 0));
		this._register(Event.any<unknown>(tree.onDidChangeModel, tree.onDidChangeCollapseState)(() => followRows.schedule()));
		this._register(this.editorService.onDidActiveEditorChange(() => {
			this._activePageRevealed = false;
			this._revealActivePage(false);
		}));
		const isFlat = observableConfigValue(CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING, false, this.configurationService);
		this._register(autorun(reader => {
			if (isFlat.read(reader)) {
				this.sessionsService.gridHost.session.read(reader);
				this._revealActivePage(false);
			}
		}));
		this._register(this.configurationService.onDidChangeConfiguration(e => {
			if (e.affectsConfiguration(CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING)) {
				this._recentProjects = this.actionsService.getPinState().recent;
				void this._update();
				void this.inboxCountsService.refresh();
			}
		}));
		this._register(runOnChange(this.inboxCountsService.counts, () => void this._update()));
		this._register(this.cloudProjectsService.model.onDidChange(() => void this._update()));
		this._register(this.cloudProjectsService.onDidChangeSections(() => void this._update()));
		this._register(this.actionsService.onDidChangePins(() => void this._update()));

		this._register(this.onDidChangeBodyVisibility(visible => {
			if (visible) {
				void this.refresh(!this._loaded);
				// Polling only lists data, so it never wakes a sandbox. It stops as soon as the view is hidden.
				this._poll.value = new CloudProjectsPolling(container, POLL_INTERVAL_MS, () => {
					void this.cloudProjectsService.model.refresh({ background: true });
					void this.inboxCountsService.refresh();
				});
			} else {
				this._poll.clear();
			}
		}));
	}

	/** Reloads the projects. */
	async refresh(showLoading = false): Promise<void> {
		this._loaded = true;
		void this.inboxCountsService.refresh(true);
		await this.cloudProjectsService.model.refresh({ showLoading });
	}

	private _createFlatList(): IFlatList {
		const isEnabled = () => this._isFlat;
		const getRecent = () => this._recentProjects;
		const getInboxCounts = () => this.inboxCountsService.counts.get();
		return {
			get enabled() { return isEnabled(); },
			get recent() { return getRecent(); },
			get inboxCounts() { return getInboxCounts(); },
		};
	}

	private async _update(): Promise<void> {
		// The view lays the tree out. Measuring it here instead would use the height of a body that is still expanding or is collapsed.
		await this._tree?.updateChildren(undefined, true);
	}

	/** Selects the row of the page in front. It only uses rows that are visible: nothing expands, opens or takes focus. */
	private _revealActivePage(rowsChanged: boolean): void {
		const tree = this._tree;
		if (!tree) {
			return;
		}
		if (this._isFlat) {
			this._selectShownProject(tree);
			return;
		}
		const elements: CloudProjectsTreeElement[] = [];
		const collect = (node: ITreeNode<Root | CloudProjectsTreeElement, FuzzyScore>) => {
			for (const child of node.collapsed ? [] : node.children) {
				if (child.visible && child.element !== ROOT) {
					elements.push(child.element);
					collect(child);
				}
			}
		};
		collect(tree.getNode());
		const rows = elements.map(element => ({
			id: element.id,
			projectId: element.type === 'group' || element.type === 'message' ? undefined : element.project.projectId,
			sectionId: element.type === 'inbox' ? CLOUD_PROJECTS_INBOX_SECTION_ID : element.type === 'section' ? element.sectionId : undefined,
			isProject: element.type === 'project',
		}));
		const { selection, found } = getCloudProjectsTreeSelection(rows, tree.getSelection()[0]?.id, getPage(this.editorService.activeEditor), rowsChanged);
		if (found && this._activePageRevealed) {
			return;
		}
		this._activePageRevealed = found;
		if (!selection) {
			return;
		}
		const selected = elements.filter(element => selection.includes(element.id));
		tree.setSelection(selected);
		if (selected.length) {
			// Keyboard navigation goes on from here, unless it is in use right now.
			if (!tree.isDOMFocused()) {
				tree.setFocus(selected);
			}
			if (tree.getRelativeTop(selected[0]) === null) {
				tree.reveal(selected[0]);
			}
		}
	}

	/** Selects the project of the page in front, or else of the chat that is shown. Any other chat has no row here. */
	private _selectShownProject(tree: WorkbenchAsyncDataTree<Root, CloudProjectsTreeElement, FuzzyScore>): void {
		const pageProjectId = getPage(this.editorService.activeEditor)?.projectId;
		const session = this.sessionsService.gridHost.session.get()?.resource;
		const isShown = ({ project }: IProjectElement) => pageProjectId !== undefined
			? project.projectId === pageProjectId
			: !!project.coordinator?.sessionId && isEqual(session, getCloudProjectsCoordinatorResource(project.coordinator.sessionId));
		const row = tree.getNode().children.map(node => node.element).find((element): element is IProjectElement => element !== ROOT && element.type === 'project' && isShown(element));
		if (tree.getSelection()[0]?.id === row?.id) {
			return;
		}
		tree.setSelection(row ? [row] : []);
		if (row && !tree.isDOMFocused()) {
			tree.setFocus([row]);
		}
	}

	protected override layoutBody(height: number, width: number): void {
		super.layoutBody(height, width);
		this._tree?.layout(height, width);
	}

	private _open(element: CloudProjectsTreeElement, browserEvent?: UIEvent): void {
		switch (element.type) {
			case 'message':
				element.action?.run();
				break;
			case 'project': {
				if (element.shared) {
					// A shared project has one conversation, addressed by the project.
					this.cloudProjectsService.requestOpenSession({ project: element.project, sessionId: element.project.projectId, shared: true });
					break;
				}
				this.actionsService.recordOpened(element.project);
				if (element.flat) {
					if (dom.isHTMLElement(browserEvent?.target) && browserEvent.target.classList.contains('badge')) {
						this._openSection(element.project, CLOUD_PROJECTS_INBOX_SECTION_ID);
					} else {
						void this.pagesService.openProject(element.project);
					}
					break;
				}
				const coordinatorSessionId = element.project.coordinator?.sessionId;
				if (coordinatorSessionId) {
					this.cloudProjectsService.requestOpenSession({ project: element.project, sessionId: coordinatorSessionId });
				}
				break;
			}
			case 'worker':
				this.cloudProjectsService.requestOpenSession({ project: element.project, sessionId: element.worker.sessionId, title: element.worker.title });
				break;
			case 'inbox':
				this._openSection(element.project, CLOUD_PROJECTS_INBOX_SECTION_ID);
				break;
			case 'section':
				this._openSection(element.project, element.sectionId);
				break;
		}
	}

	private _openSection(project: ICloudProject, sectionId: string): void {
		this._backdropGuard.value = guardModalBackdropAfterOpen(dom.getWindow(this.element));
		this.cloudProjectsService.sections.find(section => section.id === sectionId)?.open(project);
	}

	private _showContextMenu(e: ITreeContextMenuEvent<CloudProjectsTreeElement | null>): void {
		const element = e.element;
		if (element?.type !== 'project') {
			return;
		}
		const project = element.project;
		const availability = getCloudProjectActionAvailability(this.cloudProjectsService.model.writable, element.shared, project.orchestrator === true);
		const canChange = availability.rename;
		const action = (id: string, label: string, run: () => Promise<void>, enabled = canChange): IAction => toAction({ id, label, enabled, run });
		const pinned = this.actionsService.getPinState().pinned.includes(project.projectId);
		const actions: IAction[] = [
			...(element.flat && !element.shared ? [
				toAction({ id: 'cloudProjects.openInbox', label: localize('cloudProjects.openInbox', "Open Inbox"), run: () => this._openSection(project, CLOUD_PROJECTS_INBOX_SECTION_ID) }),
				new Separator(),
			] : []),
			...(element.shared ? [] : [
				toAction({
					id: 'cloudProjects.pin',
					label: pinned ? localize('cloudProjects.action.unpin', "Unpin") : localize('cloudProjects.action.pin', "Pin"),
					run: () => this.actionsService.togglePinned(project),
				}),
				toAction({ id: 'cloudProjects.copyAppLink', label: localize('cloudProjects.action.copyAppLink', "Copy VS Code Link"), run: () => this.actionsService.copyAppLink(project) }),
				new Separator(),
			]),
			...(element.shared && project.link ? [
				toAction({ id: 'cloudProjects.copyLink', label: localize('cloudProjects.action.copyLink', "Copy Link"), run: () => this.actionsService.copyLink(project) }),
				new Separator(),
			] : []),
			action('cloudProjects.rename', localize('cloudProjects.action.rename', "Rename…"), () => this.actionsService.renameProject(project)),
			action('cloudProjects.appearance', localize('cloudProjects.action.appearance', "Change Icon and Color…"), () => this.actionsService.changeAppearance(project)),
			...(element.flat ? [toAction({ id: 'cloudProjects.settings', label: localize('cloudProjects.action.settings', "Project Settings"), run: () => this._openSection(project, CLOUD_PROJECTS_SETTINGS_SECTION_ID) })] : []),
			new Separator(),
			action('cloudProjects.addRepositories', localize('cloudProjects.action.addRepositories', "Add Repositories…"), () => this.actionsService.addRepositories(project)),
			action('cloudProjects.removeRepository', localize('cloudProjects.action.removeRepository', "Remove Repository…"), () => this.actionsService.removeRepository(project), canChange && canRemoveCloudProjectRepository(project)),
			new Separator(),
			action('cloudProjects.delete', localize('cloudProjects.action.delete', "Delete…"), () => this.actionsService.deleteProject(project), availability.delete),
		];
		this.contextMenuService.showContextMenu({ getAnchor: () => e.anchor, getActions: () => actions });
	}
}
