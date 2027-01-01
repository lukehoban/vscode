/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { alert, status } from '../../../../../base/browser/ui/aria/aria.js';
import { CloudProjectsPolling } from './cloudProjectsPolling.js';
import { Codicon } from '../../../../../base/common/codicons.js';
import { Disposable, DisposableStore } from '../../../../../base/common/lifecycle.js';
import { ThemeIcon } from '../../../../../base/common/themables.js';
import { localize } from '../../../../../nls.js';
import { IOpenerService } from '../../../../../platform/opener/common/opener.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import {
	CloudProjectWorkerStatus,
	describeCloudProjectWorkerStatus,
	getCloudProjectActivityLabel,
	getCloudProjectActivityRows,
	getCloudProjectSessionRepositoryName,
	getCloudProjectWorkerStatus,
	ICloudProjectActivityRow,
} from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsActivity.js';
import { CloudProjectActivityNames } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsActivityNames.js';
import { getCloudProjectMergedPullRequests, getCloudProjectOpenPullRequests, getCloudProjectsPartialNotice, ICloudProjectOpenPullRequest } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsNeedsAttention.js';
import { sanitizeGitHubUrl } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsDataModels.js';
import { CloudProjectsOverviewModel } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsOverviewModel.js';
import { CloudProjectPullRequestStates } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsPullRequestStates.js';
import { CloudProjectHeaderLineKind, getCloudProjectAutomationRunningText, getCloudProjectAutomationStrip, getCloudProjectHeaderLines, getCloudProjectWaitingExplanation } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsOverviewPresentation.js';
import { getCloudProjectChartDays, getCloudProjectCountLines, describeCloudProjectOutputAction, describeCloudProjectOutputSource, getCloudProjectLinkLabel, ICloudProjectOutputCounts, ICloudProjectOutput } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsOverviewTypes.js';
import { CloudProjectsListStatus } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsPagedModel.js';
import { buildCloudProjectAccessibleText } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAccessibility.js';
import { setCloudProjectAccessibleText } from './cloudProjectsAccessibleText.js';
import { appendIcon, capitalizeFirst, findCloudProjectElements, appendSection, canRetryListStatus, getListStatusMessage, loadingIcon, relativeTime, singleLine, appendRefreshButton } from './cloudProjectViewUtils.js';

/** The overview re-reads on this interval while it is visible. Reads never resume a sandbox. */
const pollIntervalMs = 30_000;
const countsDays = 7;
const inboxSectionId = 'inbox';

function statusIcon(session: { readonly status?: string; readonly state?: string }): ThemeIcon {
	switch (getCloudProjectWorkerStatus(session.status, session.state)) {
		case CloudProjectWorkerStatus.Running: return ThemeIcon.modify(Codicon.sync, 'spin');
		case CloudProjectWorkerStatus.Starting: return Codicon.clock;
		case CloudProjectWorkerStatus.WaitingForAnswer: return Codicon.bell;
		case CloudProjectWorkerStatus.Completed: return Codicon.check;
		case CloudProjectWorkerStatus.Failed: return Codicon.error;
		case CloudProjectWorkerStatus.Stopped: return Codicon.debugStop;
		default: return Codicon.circleOutline;
	}
}

/** The Overview of one project: its state, the sessions working on it, recent outputs and output counts. */
export class CloudProjectOverviewView extends Disposable {

	private readonly _model: CloudProjectsOverviewModel;
	private readonly _pullRequests: CloudProjectPullRequestStates;
	private readonly _names: CloudProjectActivityNames;
	private readonly _root: HTMLElement;
	private readonly _renderStore = this._register(new DisposableStore());
	private readonly _announcedStatuses = new Map<string, string>();
	private _counts: ICloudProjectOutputCounts | undefined;
	private _countsFailed = false;
	private _lastStatus: CloudProjectsListStatus | undefined;
	private _disposed = false;

	constructor(
		private readonly _container: HTMLElement,
		private readonly _project: ICloudProject,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IOpenerService private readonly _openerService: IOpenerService,
	) {
		super();
		this._model = this._register(new CloudProjectsOverviewModel(this._cloudProjectsService.overview, _project, this._cloudProjectsService.automations));
		this._pullRequests = this._register(new CloudProjectPullRequestStates(() => this._cloudProjectsService.pullRequests));
		this._names = this._register(new CloudProjectActivityNames(_project.repositories.repositories, () => this._cloudProjectsService.data.listProjectWorkers({ projectId: _project.projectId, coordinatorSessionId: _project.coordinator?.sessionId })));
		this._root = dom.append(_container, dom.$('.cloud-project-view.cloud-project-overview'));
		this._root.setAttribute('role', 'region');
		this._root.tabIndex = -1;
		this._root.setAttribute('aria-label', localize('cloudProjects.overview.regionLabel', "Overview of {0}", singleLine(_project.name)));
		this._register({ dispose: () => this._disposed = true });

		this._register(this._model.onDidChange(() => {
			this._checkPullRequests();
			void this._names.update(this._model.activity?.sessions ?? []);
			this._render();
		}));
		this._register(this._pullRequests.onDidChange(() => this._render()));
		this._register(this._names.onDidChange(() => this._render()));
		this._register(new CloudProjectsPolling(this._root, pollIntervalMs, () => {
			void this._model.poll();
			this._checkPullRequests();
		}));
		this._render();
		void this._refresh();
	}

	/** The user opened or selected the page, as opposed to its tab being restored. */
	look(): void {
		this._model.look();
	}

	focus(): void {
		(findCloudProjectElements(this._root, element => element.tagName === 'BUTTON' || element.tagName === 'A' && element.hasAttribute('href') || element.getAttribute('tabindex') === '0')[0] ?? this._root).focus();
	}

	private async _refresh(): Promise<void> {
		await Promise.all([this._model.refresh(), this._readCounts()]);
	}

	private async _readCounts(): Promise<void> {
		const until = new Date();
		const since = new Date(until.getTime() - countsDays * 24 * 60 * 60 * 1000);
		try {
			this._counts = await this._cloudProjectsService.overview.getOutputCounts(this._project.projectId, { bucket: 'day', since: since.toISOString(), until: until.toISOString() });
			this._countsFailed = false;
		} catch {
			this._countsFailed = true;
		}
		if (!this._disposed) {
			this._render();
		}
	}

	//#region Rendering

	/** Rebuilds the view and puts focus and scroll back, so a refresh in the background never moves them. */
	private _render(): void {
		const active = this._root.ownerDocument.activeElement;
		const hadFocus = dom.isHTMLElement(active) && this._root.contains(active);
		const focusedKey = dom.isHTMLElement(active) && hadFocus ? active.dataset.key : undefined;
		const scrollTop = this._container.scrollTop;
		this._renderStore.clear();
		dom.clearNode(this._root);

		this._renderHeader();
		const model = this._model;
		const message = getListStatusMessage(model.status, 'overview');
		if (message) {
			this._renderMessage(message, model.status === CloudProjectsListStatus.Loading, canRetryListStatus(model.status));
		} else {
			this._renderSummary();
			this._renderAutomations();
			this._renderActivity();
			this._renderOpenPullRequests();
			this._renderOutputs();
			this._renderCounts();
		}

		this._container.scrollTop = scrollTop;
		if (hadFocus) {
			// An element that is gone must not drop focus to the page; the view keeps it.
			const restored = focusedKey ? findCloudProjectElements(this._root, element => element.dataset.key === focusedKey)[0] : undefined;
			(restored ?? this._root).focus({ preventScroll: true });
		}
		this._announce();
	}

	private _button(parent: HTMLElement, key: string, label: string, onClick: () => void, className = 'cloud-project-button'): HTMLButtonElement {
		const button = dom.append(parent, dom.$<HTMLButtonElement>('button', { type: 'button' }));
		button.className = className;
		button.dataset.key = key;
		button.textContent = label;
		this._renderStore.add(dom.addDisposableListener(button, dom.EventType.CLICK, onClick));
		return button;
	}

	private _renderHeader(): void {
		const header = dom.append(this._root, dom.$('.cloud-project-header'));
		dom.append(header, dom.$('h1.cloud-project-title', undefined, localize('cloudProjects.overview.title', "Overview")));
		dom.append(header, dom.$('.cloud-project-subtitle', undefined, singleLine(this._project.name)));
		const actions = dom.append(header, dom.$('.cloud-project-header-actions'));
		appendRefreshButton(actions, this._renderStore, () => {
			void this._refresh();
			this._checkPullRequests(true);
		});
	}

	private _renderMessage(text: string, loading: boolean, retry: boolean): void {
		const box = dom.append(this._root, dom.$('.cloud-project-message'));
		box.setAttribute('role', 'status');
		appendIcon(box, loading ? loadingIcon : Codicon.info);
		dom.append(box, dom.$('span', undefined, text));
		if (retry) {
			this._button(box, 'retry', localize('cloudProjects.view.retry', "Retry"), () => void this._refresh());
		}
	}

	private _renderSummary(): void {
		const model = this._model;
		const lines = getCloudProjectHeaderLines(model.condition, model.state, model.capacity);
		const needsYou = model.needsYou;
		const waiting = getCloudProjectWaitingExplanation(model.condition, model.state, model.capacity);
		if (lines.length === 0 && !needsYou && !waiting) {
			return;
		}
		const list = dom.append(this._root, dom.$('ul.cloud-project-summary'));
		for (const line of lines) {
			const item = dom.append(list, dom.$('li.cloud-project-summary-line'));
			appendIcon(item, line.kind === CloudProjectHeaderLineKind.Notice ? Codicon.warning : Codicon.info);
			dom.append(item, dom.$('span', undefined, line.text));
		}
		if (waiting) {
			const item = dom.append(list, dom.$('li.cloud-project-summary-line'));
			appendIcon(item, Codicon.clock);
			dom.append(item, dom.$('span', undefined, waiting));
		}
		if (needsYou) {
			const item = dom.append(list, dom.$('li.cloud-project-summary-line'));
			appendIcon(item, Codicon.bell);
			this._button(item, 'needs-you', localize('cloudProjects.overview.needsYou', "{0} waiting for you in the inbox", needsYou), () => {
				this._cloudProjectsService.sections.find(section => section.id === inboxSectionId)?.open(this._project);
			}, 'cloud-project-link-button');
		}
	}

	/** The automations of the project: whether each is on, its last result, and whether it runs now. */
	private _renderAutomations(): void {
		const model = this._model;
		const section = appendSection(this._root, localize('cloudProjects.overview.automations', "Automations"));
		const automations = model.automations;
		if (!automations) {
			this._renderInlineMessage(section, model.automationsFailed ? localize('cloudProjects.overview.automationsError', "Couldn't load automations.") : localize('cloudProjects.overview.automationsLoading', "Loading automations…"), model.automationsFailed, () => void model.retryAutomations());
			return;
		}
		const rows = getCloudProjectAutomationStrip(automations);
		if (rows.length === 0) {
			dom.append(section, dom.$('.cloud-project-empty', undefined, localize('cloudProjects.overview.noAutomations', "No automations yet.")));
			return;
		}
		const list = dom.append(section, dom.$('ul.cloud-project-list'));
		list.setAttribute('aria-label', localize('cloudProjects.overview.automationsList', "Automations"));
		for (const row of rows) {
			const item = dom.append(list, dom.$('li.cloud-project-row'));
			const content = dom.append(item, dom.$<HTMLButtonElement>('button.cloud-project-row-button', { type: 'button' }));
			content.dataset.key = `automation:${row.key}`;
			const name = singleLine(row.name);
			const state = row.enabled ? localize('cloudProjects.overview.automationOn', "On") : localize('cloudProjects.overview.automationOff', "Off");
			const running = getCloudProjectAutomationRunningText(row);
			const last = row.lastRun ? [row.lastRun, relativeTime(row.lastRunAt)].filter(part => !!part).join(' · ') : row.hasRun ? undefined : localize('cloudProjects.overview.automationNeverRun', "Never run");
			const parts = [state, running, last].filter((part): part is string => !!part);
			content.setAttribute('aria-label', [name, ...parts].join(', '));
			appendIcon(content, row.running > 0 ? ThemeIcon.modify(Codicon.sync, 'spin') : row.enabled ? Codicon.check : Codicon.circleSlash);
			const text = dom.append(content, dom.$('span.cloud-project-row-text'));
			dom.append(text, dom.$('span.cloud-project-row-title', undefined, name));
			dom.append(text, dom.$('span.cloud-project-row-detail', undefined, parts.join(' · ')));
			// Opening the view only reads; it never resumes a sandbox.
			this._renderStore.add(dom.addDisposableListener(content, dom.EventType.CLICK, () => this._cloudProjectsService.sections.find(section => section.id === 'automations')?.open(this._project)));
		}
	}

	private _renderActivity(): void {
		const model = this._model;
		const section = appendSection(this._root, localize('cloudProjects.overview.activity', "Activity"));
		const activity = model.activity;
		if (!activity) {
			this._renderInlineMessage(section, model.activityFailed ? localize('cloudProjects.overview.activityError', "Couldn't load activity.") : localize('cloudProjects.overview.activityLoading', "Loading activity…"), model.activityFailed);
			return;
		}
		const rows = getCloudProjectActivityRows(activity.sessions, model.openedBySessionIds, this._names);
		if (rows.length === 0) {
			dom.append(section, dom.$('.cloud-project-empty', undefined, localize('cloudProjects.overview.noActivity', "Nothing happened in the last 24 hours.")));
		} else {
			const list = dom.append(section, dom.$('ul.cloud-project-list'));
			for (const row of rows) {
				this._renderRow(list, row);
			}
		}
		if (activity.partial) {
			dom.append(section, dom.$('.cloud-project-note', undefined, localize('cloudProjects.overview.activityPartial', "This list is incomplete. Some sessions may be missing.")));
		}
		if (activity.nextCursor) {
			if (model.loadingMoreActivity) {
				this._renderInlineMessage(section, localize('cloudProjects.view.loadingMore', "Loading…"), false);
			} else {
				this._button(section, 'activity-more', model.loadMoreActivityFailed ? localize('cloudProjects.view.retryMore', "Couldn't Load More. Retry") : localize('cloudProjects.view.loadMore', "Load More"), () => void model.loadMoreActivity());
			}
		}
	}

	private _renderRow(list: HTMLElement, row: ICloudProjectActivityRow): void {
		const session = row.session;
		const label = singleLine(row.title);
		const step = session?.step?.label ? `${singleLine(session.step.label)}${session.step.done !== undefined && session.step.total ? ` (${session.step.done}/${session.step.total})` : ''}` : undefined;
		const repositoryName = session ? getCloudProjectSessionRepositoryName(session, this._project.repositories.repositories) : undefined;
		const repository = repositoryName ? singleLine(repositoryName) : undefined;
		const when = session ? relativeTime(session.lastActivityAt ?? session.startedAt) : undefined;
		const details = [repository, step, when].filter((part): part is string => !!part);
		// A folded row already says its automation and the number of runs.
		const description = row.runs !== undefined ? [capitalizeFirst(row.detail)] : [capitalizeFirst(row.detail), ...details];

		const item = dom.append(list, dom.$('li.cloud-project-row.with-icon'));
		const content = session ? dom.append(item, dom.$<HTMLButtonElement>('button', { type: 'button' })) : dom.append(item, dom.$('div'));
		content.className = 'cloud-project-row-button';
		content.dataset.key = row.key;
		// Only a row with a session is a button that can have focus; the other rows hold nothing beyond what they show.
		if (session) {
			setCloudProjectAccessibleText(content, `activity:${row.key}`, () => buildCloudProjectAccessibleText(label, description.join(' · '), session.error));
		}
		// The state is in the label and the text, not only in the icon or its colour.
		if (session) {
			content.setAttribute('aria-label', [label, ...description].join(', '));
		}
		appendIcon(content, statusIcon(session ?? { status: 'completed' }));
		const text = dom.append(content, dom.$('span.cloud-project-row-text'));
		if (row.runs === undefined) {
			dom.append(text, dom.$('span.cloud-project-row-title', undefined, label));
		}
		dom.append(text, dom.$(row.runs === undefined ? 'span.cloud-project-row-detail' : 'span.cloud-project-row-title', undefined, description.join(' · ')));
		if (session?.error) {
			dom.append(text, dom.$('span.cloud-project-row-detail', undefined, singleLine(session.error)));
		}
		if (!session) {
			return;
		}
		// Opening shows the conversation only; the sandbox starts when the user sends input.
		this._renderStore.add(dom.addDisposableListener(content, dom.EventType.CLICK, () => this._cloudProjectsService.requestOpenSession({ project: this._project, sessionId: session.sessionId })));
		for (const link of session.linkedItems) {
			this._renderLink(item, `link:${session.sessionId}:${link.url}`, this._linkLabel(link), link.url);
		}
	}

	/** The pull requests the outputs name that may be open. Those the activity shows as merged are left out without asking GitHub. */
	private _openPullRequestCandidates(): readonly ICloudProjectOpenPullRequest[] {
		const merged = getCloudProjectMergedPullRequests(this._model.activity?.sessions ?? [], this._project.repositories.repositories);
		return getCloudProjectOpenPullRequests(this._model.items).filter(pullRequest => !merged.has(pullRequest.url));
	}

	private _checkPullRequests(force = false): void {
		void this._pullRequests.check(this._openPullRequestCandidates(), force);
	}

	/** Only pull requests GitHub confirmed as open are listed as open; those that can't be read are listed apart. */
	private _renderOpenPullRequests(): void {
		const section = appendSection(this._root, localize('cloudProjects.overview.openPullRequests', "Open Pull Requests"));
		const model = this._model;
		const notice = getCloudProjectsPartialNotice({ hasMore: model.hasMore, failed: model.loadMoreFailed });
		const { open, unreadable, checking, unchecked } = this._pullRequests.group(this._openPullRequestCandidates());
		if (open.length > 0) {
			this._renderPullRequests(section, localize('cloudProjects.overview.openPullRequests', "Open Pull Requests"), open);
		} else if (!checking && !unreadable.length && !unchecked) {
			dom.append(section, dom.$('.cloud-project-empty', undefined, notice ? localize('cloudProjects.overview.noOpenPullRequestsYet', "No open pull requests in the outputs loaded so far.") : localize('cloudProjects.overview.noOpenPullRequests', "No open pull requests in this project's outputs.")));
		}
		if (checking > 0) {
			this._renderInlineMessage(section, checking === 1 ? localize('cloudProjects.overview.checkingPullRequest', "Checking 1 pull request on GitHub…") : localize('cloudProjects.overview.checkingPullRequests', "Checking {0} pull requests on GitHub…", checking), false);
		}
		if (unreadable.length > 0) {
			const text = localize('cloudProjects.overview.unreadablePullRequests', "Couldn't check whether these are open");
			this._renderInlineMessage(section, text, true, () => {
				this._checkPullRequests(true);
				this._render();
			});
			this._renderPullRequests(section, text, unreadable);
		}
		if (unchecked > 0) {
			this._button(section, 'pull-requests-more', localize('cloudProjects.overview.checkMorePullRequests', "Check More ({0})", unchecked), () => {
				this._pullRequests.allowMore();
				this._checkPullRequests();
				this._render();
			});
		}
		if (notice) {
			dom.append(section, dom.$('.cloud-project-empty', { role: 'status' }, notice));
		}
	}

	private _renderPullRequests(section: HTMLElement, name: string, pullRequests: ReadonlyArray<ICloudProjectOpenPullRequest & { readonly isDraft?: boolean }>): void {
		const list = dom.append(section, dom.$('ul.cloud-project-list'));
		list.setAttribute('aria-label', name);
		for (const pullRequest of pullRequests) {
			const item = dom.append(list, dom.$('li.cloud-project-row'));
			const text = dom.append(item, dom.$('span.cloud-project-row-text'));
			dom.append(text, dom.$('span.cloud-project-row-title', undefined, singleLine(pullRequest.label)));
			// An untitled pull request already reads "Pull request #N", so only the repository is added.
			const place = pullRequest.repository ? (pullRequest.title && pullRequest.number !== undefined ? `${pullRequest.repository}#${pullRequest.number}` : pullRequest.repository) : undefined;
			const detail = [
				place ? singleLine(place) : undefined,
				pullRequest.isDraft ? localize('cloudProjects.overview.draftPullRequest', "Draft") : undefined,
				pullRequest.lastAction ? singleLine(describeCloudProjectOutputAction(pullRequest.lastAction)) : undefined,
				relativeTime(pullRequest.createdAt),
			].filter((part): part is string => !!part).join(' · ');
			if (detail) {
				dom.append(text, dom.$('span.cloud-project-row-detail', undefined, detail));
			}
			// The link button's accessible name is "Open {label} on GitHub".
			this._renderLink(item, `pr:${pullRequest.url}`, singleLine(pullRequest.label), pullRequest.url);
		}
	}

	private _renderOutputs(): void {
		const section = appendSection(this._root, localize('cloudProjects.overview.outputs', "Recent Outputs"));
		const model = this._model;
		if (model.items.length === 0) {
			dom.append(section, dom.$('.cloud-project-empty', undefined, localize('cloudProjects.overview.noOutputs', "No outputs yet.")));
			return;
		}
		const list = dom.append(section, dom.$('ul.cloud-project-list'));
		for (const output of model.items) {
			this._renderOutput(list, output);
		}
		if (model.hasMore) {
			this._button(section, 'outputs-more', model.loadMoreFailed ? localize('cloudProjects.view.retryMore', "Couldn't Load More. Retry") : localize('cloudProjects.view.loadMore', "Load More"), () => void model.loadMore());
		}
	}

	private _renderOutput(list: HTMLElement, output: ICloudProjectOutput): void {
		const item = dom.append(list, dom.$('li.cloud-project-row'));
		const text = dom.append(item, dom.$('span.cloud-project-row-text'));
		dom.append(text, dom.$('span.cloud-project-row-title', undefined, capitalizeFirst(singleLine(output.text))));
		const detail = [describeCloudProjectOutputSource(output), relativeTime(output.createdAt)].filter((part): part is string => !!part).join(' · ');
		setCloudProjectAccessibleText(item, `output:${output.id}`, () => buildCloudProjectAccessibleText(localize('cloudProjects.overview.outputs', "Recent Outputs"), output.text, detail));
		if (detail) {
			dom.append(text, dom.$('span.cloud-project-row-detail', undefined, singleLine(detail)));
		}
		for (const link of output.links) {
			this._renderLink(item, `output:${output.id}:${link.url}`, this._linkLabel(link), link.url);
		}
		if (output.sessionId) {
			const sessionId = output.sessionId;
			this._button(item, `output-session:${output.id}`, localize('cloudProjects.overview.openSession', "Open Session"), () => this._cloudProjectsService.requestOpenSession({ project: this._project, sessionId }), 'cloud-project-link-button');
		}
		// A row with more text than its title shows, and nothing inside to focus, can be reached itself.
		if (output.text !== singleLine(output.text) && !findCloudProjectElements(item, element => element.tabIndex >= 0).length) {
			item.tabIndex = 0;
		}
	}

	/** The name of a link; a pull request without a title gets the one GitHub gave, when it was read. */
	private _linkLabel(link: { readonly url: string; readonly title?: string }): string {
		return singleLine(getCloudProjectLinkLabel(link.url, link.title || this._pullRequests.getTitle(link.url.toLowerCase())));
	}

	private _renderLink(parent: HTMLElement, key: string, label: string, url: string): void {
		// The row already shows the title, so the button names its action and the accessible name carries the title.
		this._button(parent, key, localize('cloudProjects.overview.openOnGitHub', "Open on GitHub"), () => {
			// The address was checked when it was read; it is checked again so only GitHub is ever opened.
			const checked = sanitizeGitHubUrl(url);
			if (checked) {
				void this._openerService.open(checked, { openExternal: true });
			}
		}, 'cloud-project-link-button').setAttribute('aria-label', localize('cloudProjects.overview.openLink', "Open on GitHub: {0}", label));
	}

	private _renderCounts(): void {
		const section = appendSection(this._root, localize('cloudProjects.overview.counts', "Outputs in the Last {0} Days", countsDays));
		if (this._countsFailed && !this._counts) {
			this._renderInlineMessage(section, localize('cloudProjects.overview.countsError', "Couldn't load output counts."), true, () => void this._readCounts());
			return;
		}
		const counts = this._counts;
		if (!counts) {
			this._renderInlineMessage(section, localize('cloudProjects.overview.countsLoading', "Loading output counts…"), false);
			return;
		}
		const summary = counts.partial
			? localize('cloudProjects.overview.countsPartial', "At least {0} outputs", counts.total ?? 0)
			: localize('cloudProjects.overview.countsTotal', "{0} outputs", counts.total ?? 0);
		dom.append(section, dom.$('.cloud-project-counts-total', undefined, summary));
		this._renderBars(section, counts);
		const lines = getCloudProjectCountLines(counts);
		if (lines.length > 0) {
			const list = dom.append(section, dom.$('ul.cloud-project-list'));
			for (const line of lines) {
				dom.append(list, dom.$('li.cloud-project-row', undefined, singleLine(line)));
			}
		}
	}

	/** Bars per day, with the same numbers as a list for screen readers. Without readable buckets only the totals above are shown. */
	private _renderBars(section: HTMLElement, counts: ICloudProjectOutputCounts): void {
		const days = getCloudProjectChartDays(counts);
		if (!days) {
			return;
		}
		const peak = Math.max(1, ...days.map(day => day.outputs));
		const chart = dom.append(section, dom.$('.cloud-project-chart'));
		chart.setAttribute('aria-hidden', 'true');
		for (const day of days) {
			const bar = dom.append(chart, dom.$('.cloud-project-chart-bar'));
			bar.style.height = `${Math.round((day.outputs / peak) * 100)}%`;
			bar.title = `${day.date}: ${day.outputs}`;
		}
		const text = dom.append(section, dom.$('ul.cloud-project-chart-text'));
		for (const day of days) {
			dom.append(text, dom.$('li', undefined, localize('cloudProjects.overview.chartDay', "{0}: {1} outputs", day.date, day.outputs)));
		}
	}

	private _renderInlineMessage(parent: HTMLElement, text: string, retry: boolean, onRetry: () => void = () => void this._model.refresh()): void {
		const box = dom.append(parent, dom.$('.cloud-project-message'));
		appendIcon(box, retry ? Codicon.info : loadingIcon);
		dom.append(box, dom.$('span', undefined, text));
		if (retry) {
			this._button(box, `retry:${text}`, localize('cloudProjects.view.retry', "Retry"), onRetry);
		}
	}

	//#endregion

	/** Announces loading results and changes of a session's status. Nothing is announced for an unchanged poll. */
	private _announce(): void {
		const model = this._model;
		if (model.status !== this._lastStatus) {
			this._lastStatus = model.status;
			if (model.status === CloudProjectsListStatus.Ready) {
				status(localize('cloudProjects.overview.loaded', "Overview loaded."));
			} else if (canRetryListStatus(model.status) || model.status === CloudProjectsListStatus.NoAccess || model.status === CloudProjectsListStatus.NotFound) {
				alert(getListStatusMessage(model.status, 'overview') ?? '');
			}
		}
		const sessions = model.activity?.sessions;
		if (!sessions) {
			return;
		}
		const firstRead = this._announcedStatuses.size === 0;
		const changes: string[] = [];
		for (const session of sessions) {
			const label = describeCloudProjectWorkerStatus(session.status, session.state);
			const previous = this._announcedStatuses.get(session.sessionId);
			if (!firstRead && previous !== label) {
				changes.push(localize('cloudProjects.overview.statusChanged', "{0}: {1}", singleLine(getCloudProjectActivityLabel(session, this._names)), label));
			}
			this._announcedStatuses.set(session.sessionId, label);
		}
		if (changes.length > 0) {
			status(changes.join('. '));
		}
	}
}
