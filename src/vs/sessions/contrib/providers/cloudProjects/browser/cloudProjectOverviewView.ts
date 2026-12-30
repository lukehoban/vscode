/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { alert, status } from '../../../../../base/browser/ui/aria/aria.js';
import { IntervalTimer } from '../../../../../base/common/async.js';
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
	getCloudProjectWorkerStatus,
	ICloudProjectActivitySession,
	sortCloudProjectActivity,
} from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsActivity.js';
import { sanitizeGitHubUrl } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsDataModels.js';
import { CloudProjectsOverviewModel } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsOverviewModel.js';
import { CloudProjectHeaderLineKind, getCloudProjectHeaderLines } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsOverviewPresentation.js';
import { ICloudProjectOutputCounts, ICloudProjectOutput } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsOverviewTypes.js';
import { CloudProjectsListStatus } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsPagedModel.js';
import { appendIcon, canRetryListStatus, getListStatusMessage, loadingIcon, relativeTime, singleLine } from './cloudProjectViewUtils.js';

/** The overview re-reads on this interval while it is visible. Reads never resume a sandbox. */
const pollIntervalMs = 30_000;
const countsDays = 7;
const inboxSectionId = 'inbox';

function statusIcon(session: ICloudProjectActivitySession): ThemeIcon {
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
		this._model = this._register(new CloudProjectsOverviewModel(this._cloudProjectsService.overview, _project));
		this._root = dom.append(_container, dom.$('.cloud-project-view.cloud-project-overview'));
		this._root.setAttribute('role', 'region');
		this._root.setAttribute('aria-label', localize('cloudProjects.overview.regionLabel', "Overview of {0}", singleLine(_project.name)));
		this._register({ dispose: () => this._disposed = true });

		this._register(this._model.onDidChange(() => this._render()));
		const timer = this._register(new IntervalTimer());
		timer.cancelAndSet(() => {
			if (!dom.getActiveWindow().document.hidden) {
				void this._model.poll();
			}
		}, pollIntervalMs);
		this._render();
		void this._refresh();
	}

	focus(): void {
		(this._root.querySelector<HTMLElement>('button, a[href], [tabindex="0"]') ?? this._root).focus();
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
		const focusedKey = dom.isHTMLElement(active) && this._root.contains(active) ? active.dataset.key : undefined;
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
			this._renderActivity();
			this._renderOutputs();
			this._renderCounts();
		}

		this._container.scrollTop = scrollTop;
		if (focusedKey) {
			this._root.querySelector<HTMLElement>(`[data-key="${CSS.escape(focusedKey)}"]`)?.focus({ preventScroll: true });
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
		this._button(actions, 'refresh', localize('cloudProjects.view.refresh', "Refresh"), () => void this._refresh());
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
		if (lines.length === 0 && !needsYou) {
			return;
		}
		const list = dom.append(this._root, dom.$('ul.cloud-project-summary'));
		for (const line of lines) {
			const item = dom.append(list, dom.$('li.cloud-project-summary-line'));
			appendIcon(item, line.kind === CloudProjectHeaderLineKind.Notice ? Codicon.warning : Codicon.info);
			dom.append(item, dom.$('span', undefined, line.text));
		}
		if (needsYou) {
			const item = dom.append(list, dom.$('li.cloud-project-summary-line'));
			appendIcon(item, Codicon.bell);
			this._button(item, 'needs-you', localize('cloudProjects.overview.needsYou', "{0} waiting for you in the inbox", needsYou), () => {
				this._cloudProjectsService.sections.find(section => section.id === inboxSectionId)?.open(this._project);
			}, 'cloud-project-link-button');
		}
	}

	private _renderActivity(): void {
		const model = this._model;
		const section = dom.append(this._root, dom.$('section.cloud-project-section'));
		dom.append(section, dom.$('h2', undefined, localize('cloudProjects.overview.activity', "Activity")));
		const activity = model.activity;
		if (!activity) {
			this._renderInlineMessage(section, model.activityFailed ? localize('cloudProjects.overview.activityError', "Couldn't load activity.") : localize('cloudProjects.overview.activityLoading', "Loading activity…"), model.activityFailed);
			return;
		}
		const sessions = sortCloudProjectActivity(activity.sessions.filter(session => !session.archived));
		if (sessions.length === 0) {
			dom.append(section, dom.$('.cloud-project-empty', undefined, localize('cloudProjects.overview.noActivity', "No activity yet.")));
		} else {
			const list = dom.append(section, dom.$('ul.cloud-project-list'));
			for (const session of sessions) {
				this._renderSession(list, session);
			}
		}
		if (activity.partial) {
			dom.append(section, dom.$('.cloud-project-note', undefined, localize('cloudProjects.overview.activityPartial', "This list is incomplete. Some sessions may be missing.")));
		}
		if (activity.nextCursor) {
			if (model.loadingMoreActivity) {
				this._renderInlineMessage(section, localize('cloudProjects.view.loadingMore', "Loading…"), false);
			} else {
				this._button(section, 'activity-more', localize('cloudProjects.view.loadMore', "Load More"), () => void model.loadMoreActivity());
			}
		}
	}

	private _renderSession(list: HTMLElement, session: ICloudProjectActivitySession): void {
		const label = singleLine(getCloudProjectActivityLabel(session));
		const statusLabel = describeCloudProjectWorkerStatus(session.status, session.state);
		const step = session.step?.label ? `${singleLine(session.step.label)}${session.step.done !== undefined && session.step.total ? ` (${session.step.done}/${session.step.total})` : ''}` : undefined;
		const repository = session.repositoryFullName ? singleLine(session.repositoryFullName) : undefined;
		const when = relativeTime(session.lastActivityAt ?? session.startedAt);
		const details = [repository, step, when].filter((part): part is string => !!part);

		const item = dom.append(list, dom.$('li.cloud-project-row'));
		const row = dom.append(item, dom.$<HTMLButtonElement>('button', { type: 'button' }));
		row.className = 'cloud-project-row-button';
		row.dataset.key = `session:${session.sessionId}`;
		// The state is in the label and the text, not only in the icon or its colour.
		row.setAttribute('aria-label', [label, statusLabel, ...details].join(', '));
		appendIcon(row, statusIcon(session));
		const text = dom.append(row, dom.$('span.cloud-project-row-text'));
		dom.append(text, dom.$('span.cloud-project-row-title', undefined, label));
		dom.append(text, dom.$('span.cloud-project-row-detail', undefined, [statusLabel, ...details].join(' · ')));
		if (session.error) {
			dom.append(text, dom.$('span.cloud-project-row-detail', undefined, singleLine(session.error)));
		}
		// Opening shows the conversation only; the sandbox starts when the user sends input.
		this._renderStore.add(dom.addDisposableListener(row, dom.EventType.CLICK, () => this._cloudProjectsService.requestOpenSession({ project: this._project, sessionId: session.sessionId })));
		for (const link of session.linkedItems) {
			this._renderLink(item, `link:${session.sessionId}:${link.url}`, singleLine(link.title ?? link.url), link.url);
		}
	}

	private _renderOutputs(): void {
		const section = dom.append(this._root, dom.$('section.cloud-project-section'));
		dom.append(section, dom.$('h2', undefined, localize('cloudProjects.overview.outputs', "Recent Outputs")));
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
		dom.append(text, dom.$('span.cloud-project-row-title', undefined, singleLine(output.text)));
		const when = relativeTime(output.createdAt);
		if (when) {
			dom.append(text, dom.$('span.cloud-project-row-detail', undefined, when));
		}
		for (const link of output.links) {
			this._renderLink(item, `output:${output.id}:${link.url}`, singleLine(link.title ?? link.url), link.url);
		}
		if (output.sessionId) {
			const sessionId = output.sessionId;
			this._button(item, `output-session:${output.id}`, localize('cloudProjects.overview.openSession', "Open Session"), () => this._cloudProjectsService.requestOpenSession({ project: this._project, sessionId }), 'cloud-project-link-button');
		}
	}

	private _renderLink(parent: HTMLElement, key: string, label: string, url: string): void {
		this._button(parent, key, label, () => {
			// The address was checked when it was read; it is checked again so only GitHub is ever opened.
			const checked = sanitizeGitHubUrl(url);
			if (checked) {
				void this._openerService.open(checked, { openExternal: true });
			}
		}, 'cloud-project-link-button').setAttribute('aria-label', localize('cloudProjects.overview.openLink', "Open {0} on GitHub", label));
	}

	private _renderCounts(): void {
		const section = dom.append(this._root, dom.$('section.cloud-project-section'));
		dom.append(section, dom.$('h2', undefined, localize('cloudProjects.overview.counts', "Outputs in the Last {0} Days", countsDays)));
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
		if (counts.byKindAction.length > 0) {
			const list = dom.append(section, dom.$('ul.cloud-project-list'));
			for (const entry of counts.byKindAction) {
				dom.append(list, dom.$('li.cloud-project-row', undefined, localize('cloudProjects.overview.countEntry', "{0} {1}: {2}", singleLine(entry.kind), singleLine(entry.action), entry.outputs)));
			}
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
				changes.push(localize('cloudProjects.overview.statusChanged', "{0}: {1}", singleLine(getCloudProjectActivityLabel(session)), label));
			}
			this._announcedStatuses.set(session.sessionId, label);
		}
		if (changes.length > 0) {
			status(changes.join('. '));
		}
	}
}
