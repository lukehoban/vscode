/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { ThemeIcon } from '../../../../../base/common/themables.js';
import { Codicon } from '../../../../../base/common/codicons.js';
import { findCloudProjectElements, appendRefreshButton } from './cloudProjectViewUtils.js';
import { buildCloudProjectAccessibleText, describeCloudProjectQuestionText } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAccessibility.js';
import { setCloudProjectAccessibleText } from './cloudProjectsAccessibleText.js';
import { status } from '../../../../../base/browser/ui/aria/aria.js';
import { CloudProjectsPolling } from './cloudProjectsPolling.js';
import { ICloudProjectsInboxCountsService } from './cloudProjectsInboxCounts.js';
import { ICloudProjectsDraftsService } from './cloudProjectsDraftsService.js';
import { Disposable, DisposableStore } from '../../../../../base/common/lifecycle.js';
import { getCloudProjectsPartialNotice } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsNeedsAttention.js';
import { localize } from '../../../../../nls.js';
import { INotificationService } from '../../../../../platform/notification/common/notification.js';
import { IOpenerService } from '../../../../../platform/opener/common/opener.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { canReplyToCloudProjectInboxEntry, CloudProjectInboxQuestionInput, CloudProjectInboxResponse, CloudProjectInboxWriteKind, getCloudProjectInboxDefaultInputs, getCloudProjectInboxDraftClearing, getCloudProjectInboxPermission, getCloudProjectInboxResponses, ICloudProjectInboxEntry, ICloudProjectInboxQuestion } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsDataModels.js';
import { CloudProjectsInboxModel, getCloudProjectsInboxActionUrl } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsInboxModel.js';
import {
	CLOUD_PROJECT_INBOX_GROUPS, CLOUD_PROJECT_INBOX_SORTS, CloudProjectInboxGroupBy, CloudProjectInboxNewItemTracker, CloudProjectInboxSortBy,
	describeCloudProjectInboxGroupBy, describeCloudProjectInboxKind, describeCloudProjectInboxSortBy, describeCloudProjectInboxSource, getCloudProjectSnoozePresets, groupCloudProjectInboxItems,
} from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsInboxPresentation.js';
import { CloudProjectsWriteOutcome } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsViewModelBase.js';
import { appendButton, captureFocus, describeWriteOutcome, relativeTime, restoreFocus, singleLine } from './cloudProjectInboxWorkersUtils.js';

/** How often the summary is read while the view is visible. */
const summaryRefreshMs = 2 * 60 * 1000;

interface IItemDraft {
	inputs: Record<string, CloudProjectInboxQuestionInput>;
	readonly freeform: Record<string, string>;
	reply: string;
}

/** The Inbox of one project: what needs the user, with answers, replies and snoozing. */
export class CloudProjectInboxView extends Disposable {

	private readonly _open: CloudProjectsInboxModel;
	private readonly _snoozed: CloudProjectsInboxModel;
	private readonly _history: CloudProjectsInboxModel;
	private readonly _content: HTMLElement;
	private readonly _tabs: HTMLElement;
	private readonly _itemStore = this._register(new DisposableStore());
	private readonly _messages = new Map<string, string>();
	private readonly _busy = new Set<string>();
	private readonly _snoozeOpen = new Set<string>();
	private readonly _newItems = new CloudProjectInboxNewItemTracker();
	private readonly _root: HTMLElement;
	private _renderedSignature: string | undefined;
	private _pendingFocus: string | undefined;
	private _tab: 'open' | 'history' = 'open';
	private _groupBy: CloudProjectInboxGroupBy = 'type';
	private _sortBy: CloudProjectInboxSortBy = 'priority';

	constructor(
		container: HTMLElement,
		private readonly _project: ICloudProject,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IOpenerService private readonly _openerService: IOpenerService,
		@INotificationService private readonly _notificationService: INotificationService,
		@ICloudProjectsDraftsService private readonly _drafts: ICloudProjectsDraftsService,
		@ICloudProjectsInboxCountsService inboxCountsService: ICloudProjectsInboxCountsService,
	) {
		super();
		const provider = this._cloudProjectsService.data;
		this._open = this._register(new CloudProjectsInboxModel(provider, _project.projectId));
		this._snoozed = this._register(new CloudProjectsInboxModel(provider, _project.projectId));
		this._history = this._register(new CloudProjectsInboxModel(provider, _project.projectId));

		const root = this._root = dom.append(container, dom.$('.cloud-project-inbox'));
		const header = dom.append(root, dom.$('.cp-header'));
		const main = dom.append(header, dom.$('.cp-header-main'));
		dom.append(main, dom.$('h1.cp-title', undefined, localize('cloudProjects.inbox.title', "Inbox")));
		dom.append(main, dom.$('.cp-project', undefined, _project.name));
		const actions = dom.append(main, dom.$('.cp-header-actions'));
		this._createSelect(actions, localize('cloudProjects.inbox.groupBy', "Group By"), CLOUD_PROJECT_INBOX_GROUPS, describeCloudProjectInboxGroupBy, () => this._groupBy, value => { this._groupBy = value; this._render(); });
		this._createSelect(actions, localize('cloudProjects.inbox.sortBy', "Sort By"), CLOUD_PROJECT_INBOX_SORTS, describeCloudProjectInboxSortBy, () => this._sortBy, value => { this._sortBy = value; this._render(); });
		appendRefreshButton(header, this._store, () => void this._refresh());

		this._tabs = dom.append(root, dom.$('.cp-tabs'));
		this._tabs.setAttribute('role', 'tablist');
		this._content = dom.append(root, dom.$('.cp-content', { role: 'tabpanel' }));

		for (const model of [this._open, this._snoozed, this._history]) {
			this._register(model.onDidChange(() => this._render()));
		}
		this._register(this._open.onDidChange(() => {
			if (this._open.isOpenCountKnown) {
				inboxCountsService.report(_project.projectId, this._open.openCount);
			}
		}));
		this._register(new CloudProjectsPolling(this._root, summaryRefreshMs, () => void this._refreshIfChanged()));
		this._render();
		void this._refresh();
	}

	focus(): void {
		findCloudProjectElements(this._tabs, element => element.getAttribute('role') === 'tab' && element.getAttribute('aria-selected') === 'true')[0]?.focus();
	}

	/** Catches up when the tab is shown again; the replies being typed stay. */
	reveal(): void {
		void this._refreshIfChanged();
	}

	private _createSelect<T extends string>(parent: HTMLElement, label: string, values: readonly T[], describe: (value: T) => string, get: () => T, set: (value: T) => void): void {
		const wrapper = dom.append(parent, dom.$('label.cp-select'));
		dom.append(wrapper, dom.$('span', undefined, label));
		const field = dom.append(wrapper, dom.$('span.cp-select-field'));
		const select = dom.append(field, dom.$('select')) as HTMLSelectElement;
		// The arrow shows the field opens a menu; it does not take the pointer.
		dom.append(field, dom.$('span.cp-select-arrow' + ThemeIcon.asCSSSelector(Codicon.chevronDown)));
		for (const value of values) {
			const option = dom.append(select, dom.$('option', { value }, describe(value))) as HTMLOptionElement;
			option.selected = value === get();
		}
		this._register(dom.addDisposableListener(select, dom.EventType.CHANGE, () => set(select.value as T)));
	}

	private async _refresh(): Promise<void> {
		await Promise.all([this._open.refresh(), this._snoozed.setTab('snoozed'), this._tab === 'history' ? this._history.setTab('resolved') : undefined]);
		this._announceNewItems();
		void this._cloudProjectsService.model.refresh();
	}

	/** Reads the summary and reloads only when the project's version moved or a snooze ended. */
	private async _refreshIfChanged(): Promise<void> {
		if (await this._open.refreshIfChanged()) {
			await this._snoozed.setTab('snoozed');
			this._announceNewItems();
			void this._cloudProjectsService.model.refresh();
		}
	}

	private _announceNewItems(): void {
		const fresh = this._newItems.update(this._open.items);
		if (fresh.length > 0) {
			this._notificationService.info(localize('cloudProjects.inbox.newItems', "{0} new in the inbox of {1}.", fresh.length, this._project.name));
		}
	}

	//#region Rendering

	private _render(): void {
		const signature = JSON.stringify([
			this._tab, this._groupBy, this._sortBy,
			this._open.items, this._snoozed.items, this._history.items,
			this._open.loadError, this._snoozed.loadError, this._history.loadError,
			this._open.hasMore, this._open.loading, this._history.loading, this._open.openCount,
			[...this._busy], [...this._messages], [...this._snoozeOpen],
		]);
		if (signature === this._renderedSignature) {
			return;
		}
		this._renderedSignature = signature;
		const focus = captureFocus(this._root);
		this._itemStore.clear();
		dom.clearNode(this._tabs);
		dom.clearNode(this._content);
		this._renderTabs();
		if (this._tab === 'open') {
			this._renderOpen();
		} else {
			this._renderHistory();
		}
		restoreFocus(this._root, this._pendingFocus ? { key: this._pendingFocus, selectionStart: null, selectionEnd: null } : focus);
		this._pendingFocus = undefined;
	}

	private _renderTabs(): void {
		const tabs: { id: 'open' | 'history'; label: string }[] = [
			{ id: 'open', label: localize('cloudProjects.inbox.tab.open', "Open ({0})", this._open.openCount) },
			{ id: 'history', label: localize('cloudProjects.inbox.tab.history', "History") },
		];
		for (const tab of tabs) {
			const element = dom.append(this._tabs, dom.$('button.cp-tab', { type: 'button', role: 'tab', tabindex: tab.id === this._tab ? '0' : '-1' }, tab.label));
			element.setAttribute('aria-selected', String(tab.id === this._tab));
			element.dataset.focusKey = `tab:${tab.id}`;
			if (tab.id === this._tab) {
				this._content.setAttribute('aria-label', tab.label);
			}
			this._itemStore.add(dom.addDisposableListener(element, dom.EventType.CLICK, () => void this._selectTab(tab.id)));
			this._itemStore.add(dom.addDisposableListener(element, dom.EventType.KEY_DOWN, (event: KeyboardEvent) => {
				if (event.key === 'ArrowLeft' || event.key === 'ArrowRight') {
					event.preventDefault();
					void this._selectTab(tab.id === 'open' ? 'history' : 'open');
				}
			}));
		}
	}

	private async _selectTab(tab: 'open' | 'history'): Promise<void> {
		this._tab = tab;
		this._pendingFocus = `tab:${tab}`;
		this._render();
		if (tab === 'history') {
			await this._history.setTab('resolved');
		}
	}

	private _renderOpen(): void {
		const model = this._open;
		if (model.loadError) {
			dom.append(this._content, dom.$('.cp-message.error', { role: 'alert' }, localize('cloudProjects.inbox.loadError', "Couldn't load the inbox: {0}", singleLine(model.loadError))));
		}
		if (this._snoozed.loadError) {
			dom.append(this._content, dom.$('.cp-message.error', { role: 'alert' }, localize('cloudProjects.inbox.snoozedError', "Couldn't load the snoozed items: {0}", singleLine(this._snoozed.loadError))));
		}
		const sections = groupCloudProjectInboxItems(model.items, this._snoozed.items, this._groupBy, this._sortBy);
		for (const section of sections) {
			const element = dom.append(this._content, dom.$('section.cp-section'));
			if (section.label) {
				element.setAttribute('aria-label', section.label);
				dom.append(element, dom.$('h2', undefined, localize('cloudProjects.inbox.sectionHeading', "{0} ({1})", section.label, section.items.length)));
			}
			const list = dom.append(element, dom.$('ul.cp-list'));
			for (const item of section.items) {
				this._renderItem(list, item);
			}
		}
		if (model.hasMore) {
			dom.append(this._content, dom.$('.cp-message', { role: 'status' }, getCloudProjectsPartialNotice({ hasMore: true }) ?? ''));
			appendButton(this._content, this._itemStore, localize('cloudProjects.inbox.loadMore', "Load More"), () => void model.loadMore(), { key: 'more' });
		} else if (sections.length === 0 && !model.loadError && !model.loading) {
			dom.append(this._content, dom.$('.cp-message', undefined, localize('cloudProjects.inbox.empty', "Nothing is waiting for you.")));
		} else if (model.loading && sections.length === 0) {
			dom.append(this._content, dom.$('.cp-message', undefined, localize('cloudProjects.inbox.loading', "Loading the inbox…")));
		}
	}

	private _renderHistory(): void {
		const model = this._history;
		if (model.loadError) {
			dom.append(this._content, dom.$('.cp-message.error', { role: 'alert' }, localize('cloudProjects.inbox.historyError', "Couldn't load the history: {0}", singleLine(model.loadError))));
		}
		dom.append(this._content, dom.$('.cp-message', undefined, localize('cloudProjects.inbox.historyNote', "The most recent resolved items, up to 100.")));
		const list = dom.append(this._content, dom.$('ul.cp-list'));
		for (const item of model.items) {
			this._renderItem(list, item);
		}
		if (model.items.length === 0 && !model.loadError && !model.loading) {
			dom.append(this._content, dom.$('.cp-message', undefined, localize('cloudProjects.inbox.historyEmpty', "No resolved items.")));
		}
	}

	private _getModel(item: ICloudProjectInboxEntry): CloudProjectsInboxModel {
		return item.state === 'resolved' ? this._history : item.state === 'snoozed' ? this._snoozed : this._open;
	}

	private _getDraft(item: ICloudProjectInboxEntry): IItemDraft {
		const projectId = this._project.projectId;
		// The drafts outlive this view, so that they come back when another chat was shown in between. One written for
		// a request that was since answered or replaced is not brought back.
		const version = JSON.stringify([item.state === 'resolved', item.requestId, item.questions]);
		const stored = this._drafts.get<IItemDraft>(projectId, 'inbox', item.itemId);
		if (stored?.version === version) {
			return stored.value;
		}
		const draft: IItemDraft = { inputs: getCloudProjectInboxDefaultInputs(item.questions), freeform: {}, reply: '' };
		this._drafts.set(projectId, 'inbox', item.itemId, { version, value: draft });
		return draft;
	}

	private _renderItem(list: HTMLElement, item: ICloudProjectInboxEntry): void {
		const element = dom.append(list, dom.$('li.cp-item'));
		const title = item.title ? singleLine(item.title) : describeCloudProjectInboxKind(item.kind);
		element.setAttribute('aria-label', localize('cloudProjects.inbox.itemLabel', "{0}: {1}", describeCloudProjectInboxKind(item.kind), title));
		const head = dom.append(element, dom.$('.cp-item-head'));
		dom.append(head, dom.$('span.cp-kind', undefined, describeCloudProjectInboxKind(item.kind)));
		dom.append(head, dom.$('h3.cp-item-title', undefined, title));
		const meta = [describeCloudProjectInboxSource(item.source), item.repository, relativeTime(item.createdAt)].filter((part): part is string => !!part);
		dom.append(element, dom.$('.cp-item-meta', undefined, meta.join(' · ')));
		const isPermissionItem = getCloudProjectInboxPermission(item).isPermission;
		setCloudProjectAccessibleText(element, `item:${item.itemId}`, () => buildCloudProjectAccessibleText(title, meta.join(' · '), item.requestText ?? item.body, ...item.questions.map(describeCloudProjectQuestionText)));
		if (item.body && !(isPermissionItem && item.requestText)) {
			dom.append(element, dom.$('.cp-item-body', undefined, item.body.length > 1000 ? `${item.body.slice(0, 1000)}…` : item.body));
		}
		if (item.state === 'snoozed' && item.snoozedUntil) {
			dom.append(element, dom.$('.cp-item-meta', undefined, localize('cloudProjects.inbox.snoozedUntil', "Snoozed until {0}", new Date(item.snoozedUntil).toLocaleString())));
		}
		if (item.answering) {
			dom.append(element, dom.$('.cp-message', undefined, localize('cloudProjects.inbox.sending', "Your answer is being sent…")));
		}
		if (item.released) {
			dom.append(element, dom.$('.cp-message.error', undefined, localize('cloudProjects.inbox.released', "This item was released and your answer was not delivered. Open it again to answer.")));
		}
		if (item.state === 'resolved' && item.resolution?.effectStatus === 'failed') {
			dom.append(element, dom.$('.cp-message.error', undefined, localize('cloudProjects.inbox.effectFailed', "Your answer was sent, but its action didn't apply.")));
		} else if (item.state === 'resolved' && item.resolution?.effectStatus === 'withdrawn') {
			dom.append(element, dom.$('.cp-message', undefined, localize('cloudProjects.inbox.effectWithdrawn', "Your answer was withdrawn and wasn't used.")));
		}
		const message = this._messages.get(item.itemId);
		if (message) {
			dom.append(element, dom.$('.cp-message.error', { role: 'alert' }, message));
		}
		if (item.state === 'resolved') {
			return;
		}

		const permission = getCloudProjectInboxPermission(item);
		if (permission.isPermission) {
			this._renderPermission(element, item, permission.canAllow);
		} else if (item.answerable && item.questions.length > 0) {
			this._renderQuestions(element, item);
		}
		this._renderActions(element, item, permission.isPermission, permission.canAllow);
		if (canReplyToCloudProjectInboxEntry(item)) {
			this._renderReply(element, item);
		}
	}

	private _renderPermission(element: HTMLElement, item: ICloudProjectInboxEntry, canAllow: boolean): void {
		if (canAllow && item.requestText) {
			const text = dom.append(element, dom.$('pre.cp-request', { tabindex: '0', role: 'region' }, item.requestText));
			text.setAttribute('aria-label', localize('cloudProjects.inbox.requestLabel', "Full request"));
		} else {
			dom.append(element, dom.$('.cp-message', undefined, localize('cloudProjects.inbox.requestUnavailable', "The full request isn't available here, so it can't be allowed from the inbox.")));
		}
	}

	private _renderQuestions(element: HTMLElement, item: ICloudProjectInboxEntry): void {
		const draft = this._getDraft(item);
		for (const question of item.questions) {
			const group = dom.append(element, dom.$('fieldset.cp-question'));
			const prompt = singleLine(question.text || question.title || localize('cloudProjects.inbox.question', "Question"));
			dom.append(group, dom.$('legend', undefined, question.required ? prompt : localize('cloudProjects.inbox.optional', "{0} (optional)", prompt)));
			this._renderQuestionControl(group, item, question, draft);
		}
	}

	private _renderQuestionControl(group: HTMLElement, item: ICloudProjectInboxEntry, question: ICloudProjectInboxQuestion, draft: IItemDraft): void {
		const name = `${item.itemId}:${question.id}`;
		const choice = (label: string, type: 'radio' | 'checkbox', checked: boolean, onChange: (checked: boolean) => void) => {
			const row = dom.append(group, dom.$('label.cp-choice'));
			const input = dom.append(row, dom.$('input', { type, name })) as HTMLInputElement;
			input.checked = checked;
			input.dataset.focusKey = `${name}:${label}`;
			dom.append(row, dom.$('span', undefined, singleLine(label)));
			this._itemStore.add(dom.addDisposableListener(input, dom.EventType.CHANGE, () => onChange(input.checked)));
			return input;
		};
		let skipInput: HTMLInputElement | undefined;
		let freeformInput: HTMLInputElement | undefined;
		const skip = () => {
			if (!question.required) {
				skipInput = choice(localize('cloudProjects.inbox.skip', "Skip This Question"), 'radio', draft.inputs[question.id] === undefined && !draft.freeform[question.id]?.trim(), () => {
					delete draft.inputs[question.id];
					delete draft.freeform[question.id];
					if (freeformInput) {
						freeformInput.value = '';
					}
				});
			}
		};
		const freeform = () => {
			if (question.allowFreeformInput) {
				const input = dom.append(group, dom.$('input.cp-input', { type: 'text' })) as HTMLInputElement;
				input.value = draft.freeform[question.id] ?? '';
				input.setAttribute('aria-label', localize('cloudProjects.inbox.otherAnswer', "Other answer for {0}", singleLine(question.text || question.title || question.id)));
				input.dataset.focusKey = `${name}:freeform`;
				freeformInput = input;
				this._itemStore.add(dom.addDisposableListener(input, dom.EventType.INPUT, () => {
					draft.freeform[question.id] = input.value;
					if (skipInput && input.value.trim()) {
						skipInput.checked = false;
					}
				}));
			}
		};
		switch (question.kind) {
			case 'single-select':
				for (const option of question.choices) {
					choice(option.label, 'radio', draft.inputs[question.id] === option.id, () => { draft.inputs[question.id] = option.id; });
				}
				skip();
				freeform();
				break;
			case 'multi-select':
				for (const option of question.choices) {
					const selected = (): string[] => Array.isArray(draft.inputs[question.id]) ? [...draft.inputs[question.id] as readonly string[]] : [];
					choice(option.label, 'checkbox', selected().includes(option.id), checked => {
						draft.inputs[question.id] = checked ? [...selected(), option.id] : selected().filter(id => id !== option.id);
					});
				}
				freeform();
				break;
			case 'boolean':
				choice(localize('cloudProjects.inbox.yes', "Yes"), 'radio', draft.inputs[question.id] === true, () => { draft.inputs[question.id] = true; });
				choice(localize('cloudProjects.inbox.no', "No"), 'radio', draft.inputs[question.id] === false, () => { draft.inputs[question.id] = false; });
				skip();
				break;
			case 'text':
			case 'number':
			case 'integer': {
				const input = dom.append(group, dom.$('input.cp-input', { type: question.kind === 'text' ? 'text' : 'number' })) as HTMLInputElement;
				const current = draft.inputs[question.id];
				input.value = current === undefined ? '' : String(current);
				input.setAttribute('aria-label', singleLine(question.text || question.title || question.id));
				if (question.minimum !== undefined) {
					input.min = String(question.minimum);
				}
				if (question.maximum !== undefined) {
					input.max = String(question.maximum);
				}
				input.dataset.focusKey = `${name}:input`;
				this._itemStore.add(dom.addDisposableListener(input, dom.EventType.INPUT, () => {
					draft.inputs[question.id] = question.kind === 'text' ? input.value : (input.value.trim() ? Number(input.value) : undefined);
				}));
				break;
			}
			default:
				dom.append(group, dom.$('.cp-message', undefined, localize('cloudProjects.inbox.unsupportedQuestion', "This question can't be answered here.")));
		}
	}

	private _renderActions(element: HTMLElement, item: ICloudProjectInboxEntry, isPermission: boolean, canAllow: boolean): void {
		const row = dom.append(element, dom.$('.cp-actions'));
		const busy = this._busy.has(item.itemId);
		const key = (name: string) => `${item.itemId}:${name}`;
		const respond = (response: CloudProjectInboxResponse) => void this._write(item, response === 'accept' || response === 'decline' || response === 'cancel' ? response : 'answer', () => this._getModel(item).respond(item, response));
		if (item.state === 'open') {
			if (isPermission) {
				if (canAllow) {
					appendButton(row, this._itemStore, localize('cloudProjects.inbox.allow', "Allow"), () => respond('accept'), { secondary: false, disabled: busy, key: key('allow') });
				} else if (item.sessionId) {
					appendButton(row, this._itemStore, localize('cloudProjects.inbox.openSession', "Open Session"), () => this._openSession(item), { disabled: busy, key: key('open') });
				}
				appendButton(row, this._itemStore, localize('cloudProjects.inbox.deny', "Deny"), () => respond('decline'), { disabled: busy, key: key('deny') });
			} else {
				const hasQuestions = item.answerable && item.questions.length > 0;
				const responses = getCloudProjectInboxResponses(item);
				if (hasQuestions) {
					appendButton(row, this._itemStore, localize('cloudProjects.inbox.continue', "Continue"), () => void this._write(item, 'answer', () => this._getModel(item).answer(item, this._getDraft(item).inputs, { freeform: this._getDraft(item).freeform })), { secondary: false, disabled: busy, key: key('continue') });
				}
				if (!item.answerable) {
					dom.append(element, dom.$('.cp-message', undefined, localize('cloudProjects.inbox.notAnswerable', "This can't be answered here. Use the actions on this item or open the session.")));
				}
				for (const response of item.answerable ? responses : []) {
					if (response === 'accept' && (item.kind !== 'task' || hasQuestions)) {
						continue;
					}
					appendButton(row, this._itemStore, getResponseLabel(item.kind, response), () => respond(response), { secondary: response !== 'accept', disabled: busy || !item.answerable, key: key(response) });
				}
			}
		}
		for (const action of item.actions) {
			const url = getCloudProjectsInboxActionUrl(action);
			if (url) {
				const label = action.kind === 'approve' ? localize('cloudProjects.inbox.approveOnGitHub', "Approve on GitHub")
					: action.kind === 'merge' ? localize('cloudProjects.inbox.mergeOnGitHub', "Merge on GitHub")
						: localize('cloudProjects.inbox.openOnGitHub', "Open on GitHub");
				appendButton(row, this._itemStore, label, () => void this._openerService.open(url, { openExternal: true }), { key: key(`url:${url}`) });
			}
		}
		if (item.state === 'open' || item.state === 'snoozed') {
			const snoozed = item.state === 'snoozed';
			appendButton(row, this._itemStore, snoozed ? localize('cloudProjects.inbox.changeSnooze', "Change Snooze") : localize('cloudProjects.inbox.snooze', "Snooze"), () => {
				if (!this._snoozeOpen.delete(item.itemId)) {
					this._snoozeOpen.add(item.itemId);
				}
				this._render();
			}, { disabled: busy, key: key('snooze') });
			if (snoozed) {
				appendButton(row, this._itemStore, localize('cloudProjects.inbox.bringBack', "Bring Back Now"), () => void this._write(item, 'snooze', () => this._getModel(item).snooze(item.itemId, null)), { disabled: busy, key: key('bringBack') });
			}
			if (this._snoozeOpen.has(item.itemId)) {
				const presets = dom.append(element, dom.$('.cp-actions.cp-snooze'));
				presets.setAttribute('role', 'group');
				presets.setAttribute('aria-label', localize('cloudProjects.inbox.snoozeUntil', "Snooze Until"));
				for (const preset of getCloudProjectSnoozePresets(new Date())) {
					appendButton(presets, this._itemStore, preset.label, () => {
						this._snoozeOpen.delete(item.itemId);
						void this._write(item, 'snooze', () => this._getModel(item).snooze(item.itemId, preset.until.toISOString()));
					}, { disabled: busy, key: key(`preset:${preset.id}`) });
				}
			}
		}
	}

	private _renderReply(element: HTMLElement, item: ICloudProjectInboxEntry): void {
		const draft = this._getDraft(item);
		const row = dom.append(element, dom.$('.cp-reply'));
		const input = dom.append(row, dom.$('textarea.cp-input', { rows: '2', maxlength: '2000' })) as HTMLTextAreaElement;
		input.value = draft.reply;
		input.placeholder = localize('cloudProjects.inbox.replyPlaceholder', "Send a message to the worker about this item (this does not answer it)");
		input.setAttribute('aria-label', localize('cloudProjects.inbox.replyLabel', "Message the Worker About This Item"));
		input.dataset.focusKey = `${item.itemId}:reply`;
		this._itemStore.add(dom.addDisposableListener(input, dom.EventType.INPUT, () => { draft.reply = input.value; }));
		appendButton(row, this._itemStore, localize('cloudProjects.inbox.sendReply', "Send Reply"), () => void this._write(item, 'reply', () => this._getModel(item).reply(item, draft.reply)), { disabled: this._busy.has(item.itemId), key: `${item.itemId}:sendReply` });
	}

	//#endregion

	private _openSession(item: ICloudProjectInboxEntry): void {
		if (item.sessionId) {
			this._cloudProjectsService.requestOpenSession({ project: this._project, sessionId: item.sessionId });
		}
	}

	/** Runs one write at a time per item. Only the part of the draft the write used is dropped, and only when it succeeds. */
	private async _write(item: ICloudProjectInboxEntry, kind: CloudProjectInboxWriteKind, run: () => Promise<CloudProjectsWriteOutcome>): Promise<void> {
		if (this._busy.has(item.itemId)) {
			return;
		}
		this._busy.add(item.itemId);
		this._messages.delete(item.itemId);
		this._render();
		try {
			const outcome = await run();
			const message = describeWriteOutcome(outcome);
			if (message) {
				this._messages.set(item.itemId, message);
				status(message);
			} else {
				const clearing = getCloudProjectInboxDraftClearing(kind);
				const draft = this._getDraft(item);
				if (clearing.answers) {
					draft.inputs = {};
					for (const key of Object.keys(draft.freeform)) {
						delete draft.freeform[key];
					}
				}
				if (clearing.reply) {
					draft.reply = '';
				}
				status(localize('cloudProjects.inbox.done', "Done."));
			}
			void this._cloudProjectsService.model.refresh();
			void this._snoozed.setTab('snoozed');
		} finally {
			this._busy.delete(item.itemId);
			this._render();
		}
	}
}

function getResponseLabel(kind: string, response: CloudProjectInboxResponse): string {
	if (kind === 'task') {
		return response === 'accept' ? localize('cloudProjects.inbox.taskDone', "Done")
			: response === 'decline' ? localize('cloudProjects.inbox.taskWontDo', "Won't Do")
				: localize('cloudProjects.inbox.taskDismiss', "Dismiss");
	}
	return response === 'decline' ? localize('cloudProjects.inbox.decline', "Decline") : localize('cloudProjects.inbox.dismiss', "Dismiss");
}
