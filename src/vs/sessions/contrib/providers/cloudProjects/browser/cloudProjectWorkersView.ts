/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { findCloudProjectElements, appendRefreshButton } from './cloudProjectViewUtils.js';
import { status } from '../../../../../base/browser/ui/aria/aria.js';
import { Disposable, DisposableStore } from '../../../../../base/common/lifecycle.js';
import { localize } from '../../../../../nls.js';
import { IDialogService } from '../../../../../platform/dialogs/common/dialogs.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { ICloudProjectSessionSummary } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsDataModels.js';
import { CloudProjectsWriteOutcome } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsViewModelBase.js';
import { CloudProjectsWorkersModel, CloudProjectsWorkersView } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsWorkersModel.js';
import { describeCloudProjectsArchiveFinishedResult, describeCloudProjectWorkerStatus, groupCloudProjectWorkers, isCloudProjectWorkerSectionCollapsed } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsWorkersPresentation.js';
import { appendButton, captureFocus, describeWriteOutcome, relativeTime, restoreFocus, singleLine } from './cloudProjectInboxWorkersUtils.js';

type WorkerEdit = { readonly sessionId: string; readonly mode: 'message' | 'rename' };

/** The workers of one project's coordinator: what each is doing, with open, message, rename and archive. */
export class CloudProjectWorkersView extends Disposable {

	private readonly _model: CloudProjectsWorkersModel | undefined;
	private readonly _tabs: HTMLElement;
	private readonly _content: HTMLElement;
	private readonly _rowStore = this._register(new DisposableStore());
	private readonly _busy = new Set<string>();
	private readonly _messages = new Map<string, string>();
	private readonly _drafts = new Map<string, string>();
	private readonly _collapsed = new Map<string, boolean>();
	private readonly _root: HTMLElement;
	private _renderedSignature: string | undefined;
	private _pendingFocus: string | undefined;
	private _edit: WorkerEdit | undefined;
	private _headerActions: HTMLElement | undefined;
	private _archiveMessage: string | undefined;
	private _archiving = false;

	constructor(
		container: HTMLElement,
		private readonly _project: ICloudProject,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IDialogService private readonly _dialogService: IDialogService,
	) {
		super();
		const root = this._root = dom.append(container, dom.$('.cloud-project-workers'));
		const header = dom.append(root, dom.$('.cp-header'));
		const main = dom.append(header, dom.$('.cp-header-main'));
		dom.append(main, dom.$('h1.cp-title', undefined, localize('cloudProjects.workers.title', "Workers")));
		dom.append(main, dom.$('.cp-project', undefined, _project.name));
		const coordinatorSessionId = _project.coordinator?.sessionId;
		this._tabs = dom.append(root, dom.$('.cp-tabs'));
		this._tabs.setAttribute('role', 'tablist');
		this._content = dom.append(root, dom.$('.cp-content', { role: 'tabpanel' }));
		if (!coordinatorSessionId) {
			dom.append(this._content, dom.$('.cp-message', undefined, localize('cloudProjects.workers.noCoordinator', "This project has no coordinator yet, so it has no workers.")));
			return;
		}
		const model = this._model = this._register(new CloudProjectsWorkersModel(this._cloudProjectsService.data, coordinatorSessionId, _project.projectId));
		this._headerActions = dom.append(main, dom.$('.cp-header-actions'));
		appendRefreshButton(header, this._store, () => { this._archiveMessage = undefined; void model.refresh(); });
		this._register(this._model.onDidChange(() => this._render()));
		this._render();
		void this._model.refresh();
	}

	focus(): void {
		(findCloudProjectElements(this._tabs, element => element.getAttribute('aria-selected') === 'true')[0] ?? this._content).focus();
	}

	private _render(): void {
		const model = this._model;
		if (!model) {
			return;
		}
		const signature = JSON.stringify([
			model.view, model.workers, model.complete, model.loadError, model.loading, this._edit,
			[...this._busy], [...this._messages], [...this._collapsed], this._archiveMessage, this._archiving,
		]);
		if (signature === this._renderedSignature) {
			return;
		}
		this._renderedSignature = signature;
		const focus = captureFocus(this._root);
		this._rowStore.clear();
		this._renderHeaderActions(model);
		dom.clearNode(this._tabs);
		dom.clearNode(this._content);
		for (const view of ['active', 'archived'] as const) {
			const label = view === 'active' ? localize('cloudProjects.workers.tab.active', "Active") : localize('cloudProjects.workers.tab.archived', "Archived");
			const tab = dom.append(this._tabs, dom.$('button.cp-tab', { type: 'button', role: 'tab', tabindex: view === model.view ? '0' : '-1' }, label));
			tab.setAttribute('aria-selected', String(view === model.view));
			tab.dataset.focusKey = `tab:${view}`;
			if (view === model.view) {
				this._content.setAttribute('aria-label', label);
			}
			this._rowStore.add(dom.addDisposableListener(tab, dom.EventType.CLICK, () => { this._pendingFocus = `tab:${view}`; this._archiveMessage = undefined; void model.setView(view); }));
			this._rowStore.add(dom.addDisposableListener(tab, dom.EventType.KEY_DOWN, (event: KeyboardEvent) => {
				if (event.key === 'ArrowLeft' || event.key === 'ArrowRight') {
					event.preventDefault();
					const next = view === 'active' ? 'archived' : 'active';
					this._pendingFocus = `tab:${next}`;
					this._archiveMessage = undefined;
					void model.setView(next);
				}
			}));
		}
		if (this._archiveMessage) {
			dom.append(this._content, dom.$('.cp-message', { role: 'status' }, this._archiveMessage));
		}
		if (model.loadError) {
			dom.append(this._content, dom.$('.cp-message.error', { role: 'alert' }, localize('cloudProjects.workers.loadError', "Couldn't load the workers: {0}", singleLine(model.loadError))));
		}
		if (!model.complete) {
			dom.append(this._content, dom.$('.cp-message', { role: 'status' }, localize('cloudProjects.workers.partial', "Only part of the workers could be loaded, so this list and its counts may be incomplete. Refresh to try again.")));
		}
		if (model.view === 'active') {
			const sections = groupCloudProjectWorkers(model.workers, Date.now());
			for (const section of sections) {
				const collapsed = isCloudProjectWorkerSectionCollapsed(section, sections, this._collapsed.get(section.id));
				const element = dom.append(this._content, dom.$('section.cp-section'));
				element.setAttribute('aria-label', section.label);
				const heading = dom.append(element, dom.$('h2'));
				const toggle = dom.append(heading, dom.$('button.cp-section-toggle', { type: 'button' }, localize('cloudProjects.workers.sectionHeading', "{0} ({1})", section.label, section.workers.length)));
				toggle.setAttribute('aria-expanded', String(!collapsed));
				toggle.dataset.focusKey = `section:${section.id}`;
				this._rowStore.add(dom.addDisposableListener(toggle, dom.EventType.CLICK, () => {
					this._collapsed.set(section.id, !collapsed);
					this._render();
				}));
				if (!collapsed) {
					this._renderList(element, section.workers);
				}
			}
		} else {
			this._renderList(this._content, model.workers);
		}
		if (model.workers.length === 0 && !model.loadError && !model.loading) {
			dom.append(this._content, dom.$('.cp-message', undefined, model.view === 'active' ? localize('cloudProjects.workers.empty', "No workers.") : localize('cloudProjects.workers.emptyArchived', "No archived workers.")));
		}
		restoreFocus(this._root, this._pendingFocus ? { key: this._pendingFocus, selectionStart: null, selectionEnd: null } : focus);
		this._pendingFocus = undefined;
	}

	private _renderHeaderActions(model: CloudProjectsWorkersModel): void {
		const actions = this._headerActions;
		if (!actions) {
			return;
		}
		dom.clearNode(actions);
		const finished = model.getFinishedWorkers().length;
		if (model.view === 'active' && finished > 0) {
			appendButton(actions, this._rowStore, localize('cloudProjects.workers.archiveFinished', "Archive All Finished"), () => void this._archiveFinished(), { disabled: this._archiving, ariaLabel: localize('cloudProjects.workers.archiveFinishedLabel', "Archive All Finished ({0})", finished), key: 'archiveFinished' });
		}
	}

	/** Confirms with the count, then archives only workers that are still finished; running and waiting ones are never touched. */
	private async _archiveFinished(): Promise<void> {
		const model = this._model;
		const workers = model?.getFinishedWorkers() ?? [];
		if (!model || this._archiving || workers.length === 0) {
			return;
		}
		const { confirmed } = await this._dialogService.confirm({
			message: workers.length === 1
				? localize('cloudProjects.workers.archiveFinished.confirmOne', "Archive 1 finished worker?")
				: localize('cloudProjects.workers.archiveFinished.confirm', "Archive {0} finished workers?", workers.length),
			detail: localize('cloudProjects.workers.archiveFinished.detail', "Finished or idle workers are archived. Workers that are running or waiting for input, and workers with a descendant that is not finished, are left alone. You can unarchive them later."),
			primaryButton: localize({ key: 'cloudProjects.workers.archiveFinished.button', comment: ['&& denotes a mnemonic'] }, "&&Archive"),
		});
		if (!confirmed) {
			return;
		}
		this._archiving = true;
		this._archiveMessage = undefined;
		this._render();
		try {
			this._archiveMessage = describeCloudProjectsArchiveFinishedResult(await model.archiveFinished(workers.map(worker => worker.sessionId)));
			status(this._archiveMessage);
		} finally {
			this._archiving = false;
			this._render();
		}
	}

	private _renderList(parent: HTMLElement, workers: readonly ICloudProjectSessionSummary[]): void {
		const list = dom.append(parent, dom.$('ul.cp-list'));
		for (const worker of workers) {
			this._renderWorker(list, worker);
		}
	}

	private _renderWorker(list: HTMLElement, worker: ICloudProjectSessionSummary): void {
		const model = this._model!;
		const statusLabel = describeCloudProjectWorkerStatus(worker);
		const title = singleLine(worker.title || worker.sessionId);
		const element = dom.append(list, dom.$('li.cp-item'));
		element.setAttribute('aria-label', localize('cloudProjects.workers.rowLabel', "{0}, {1}", title, statusLabel));
		const head = dom.append(element, dom.$('.cp-item-head'));
		dom.append(head, dom.$('span.cp-kind', undefined, statusLabel));
		dom.append(head, dom.$('h3.cp-item-title', undefined, title));
		const updated = relativeTime(worker.updatedAt);
		if (updated) {
			dom.append(element, dom.$('.cp-item-meta', undefined, localize('cloudProjects.workers.updated', "Updated {0}", updated)));
		}
		const message = this._messages.get(worker.sessionId);
		if (message) {
			dom.append(element, dom.$('.cp-message.error', { role: 'alert' }, message));
		}
		const busy = this._busy.has(worker.sessionId);
		const key = (name: string) => `${worker.sessionId}:${name}`;
		const row = dom.append(element, dom.$('.cp-actions'));
		appendButton(row, this._rowStore, localize('cloudProjects.workers.open', "Open"), () => this._cloudProjectsService.requestOpenSession({ project: this._project, sessionId: worker.sessionId, title: worker.title }), { secondary: false, ariaLabel: localize('cloudProjects.workers.openLabel', "Open {0}", title), key: key('open') });
		if (model.view === 'active') {
			appendButton(row, this._rowStore, localize('cloudProjects.workers.message', "Send Message"), () => this._startEdit(worker, 'message'), { disabled: busy, key: key('message') });
			appendButton(row, this._rowStore, localize('cloudProjects.workers.rename', "Rename"), () => this._startEdit(worker, 'rename'), { disabled: busy, key: key('rename') });
			appendButton(row, this._rowStore, localize('cloudProjects.workers.close', "Close"), () => void this._close(worker), { disabled: busy, ariaLabel: localize('cloudProjects.workers.closeLabel', "Close {0}", title), key: key('close') });
			appendButton(row, this._rowStore, model.isRunning(worker) ? localize('cloudProjects.workers.cancelArchive', "Cancel and Archive") : localize('cloudProjects.workers.archive', "Archive"), () => void this._write(worker, () => model.archive(worker)), { disabled: busy, key: key('archive') });
		} else {
			appendButton(row, this._rowStore, localize('cloudProjects.workers.unarchive', "Unarchive"), () => void this._write(worker, () => model.unarchive(worker.sessionId)), { disabled: busy, key: key('unarchive') });
		}
		if (this._edit?.sessionId === worker.sessionId) {
			this._renderEdit(element, worker, this._edit.mode, busy);
		}
	}

	/** Close does more than Archive, so it says exactly what it does and asks first. */
	private async _close(worker: ICloudProjectSessionSummary): Promise<void> {
		const model = this._model;
		if (!model || this._busy.has(worker.sessionId)) {
			return;
		}
		const { confirmed } = await this._dialogService.confirm({
			message: localize('cloudProjects.workers.close.confirm', "Close this session?"),
			detail: localize('cloudProjects.workers.close.detail', "Closing archives the session, stops its current work and releases the issues and pull requests it holds. You can restore it later, but it does not get those items back."),
			primaryButton: localize({ key: 'cloudProjects.workers.close.button', comment: ['&& denotes a mnemonic'] }, "&&Close"),
		});
		if (confirmed) {
			await this._write(worker, () => model.close(worker));
		}
	}

	private _startEdit(worker: ICloudProjectSessionSummary, mode: WorkerEdit['mode']): void {
		this._edit = { sessionId: worker.sessionId, mode };
		if (mode === 'rename' && !this._drafts.has(`${worker.sessionId}:rename`)) {
			this._drafts.set(`${worker.sessionId}:rename`, worker.title ?? '');
		}
		this._pendingFocus = `${worker.sessionId}:edit`;
		this._render();
	}

	private _renderEdit(element: HTMLElement, worker: ICloudProjectSessionSummary, mode: WorkerEdit['mode'], busy: boolean): void {
		const model = this._model!;
		const draftKey = `${worker.sessionId}:${mode}`;
		const row = dom.append(element, dom.$('.cp-reply'));
		const input = dom.append(row, dom.$('input.cp-input', { type: 'text' })) as HTMLInputElement;
		input.value = this._drafts.get(draftKey) ?? '';
		input.setAttribute('aria-label', mode === 'message' ? localize('cloudProjects.workers.messageLabel', "Message to the worker") : localize('cloudProjects.workers.renameLabel', "New name"));
		input.dataset.focusKey = `${worker.sessionId}:edit`;
		this._rowStore.add(dom.addDisposableListener(input, dom.EventType.INPUT, () => this._drafts.set(draftKey, input.value)));
		const submit = () => void this._write(worker, () => mode === 'message' ? model.message(worker.sessionId, input.value) : model.rename(worker.sessionId, input.value), () => {
			this._drafts.delete(draftKey);
			this._edit = undefined;
		});
		this._rowStore.add(dom.addDisposableListener(input, dom.EventType.KEY_DOWN, (event: KeyboardEvent) => {
			if (event.key === 'Enter') {
				event.preventDefault();
				submit();
			} else if (event.key === 'Escape') {
				event.stopPropagation();
				this._edit = undefined;
				this._render();
			}
		}));
		appendButton(row, this._rowStore, mode === 'message' ? localize('cloudProjects.workers.send', "Send") : localize('cloudProjects.workers.save', "Save"), submit, { secondary: false, disabled: busy, key: `${worker.sessionId}:submit` });
	}

	/** Runs one write at a time per worker; the text typed is kept unless the write finished. */
	private async _write(worker: ICloudProjectSessionSummary, run: () => Promise<CloudProjectsWriteOutcome>, onDone?: () => void): Promise<void> {
		if (this._busy.has(worker.sessionId)) {
			return;
		}
		this._busy.add(worker.sessionId);
		this._messages.delete(worker.sessionId);
		this._render();
		try {
			const outcome = await run();
			const message = describeWriteOutcome(outcome);
			if (message) {
				this._messages.set(worker.sessionId, message);
				status(message);
			} else {
				onDone?.();
				status(outcome.kind === 'done' && outcome.notice ? outcome.notice : localize('cloudProjects.workers.done', "Done."));
			}
		} finally {
			this._busy.delete(worker.sessionId);
			this._render();
		}
	}
}

export type { CloudProjectsWorkersView };
