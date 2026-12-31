/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import * as dom from '../../../../../base/browser/dom.js';
import { alert, status } from '../../../../../base/browser/ui/aria/aria.js';
import { VSBuffer } from '../../../../../base/common/buffer.js';
import { CloudProjectsPolling } from './cloudProjectsPolling.js';
import { Codicon } from '../../../../../base/common/codicons.js';
import { Disposable, DisposableStore } from '../../../../../base/common/lifecycle.js';
import { URI } from '../../../../../base/common/uri.js';
import { localize } from '../../../../../nls.js';
import { IFileDialogService } from '../../../../../platform/dialogs/common/dialogs.js';
import { IMarkdownRendererService } from '../../../../../platform/markdown/browser/markdownRenderer.js';
import { IOpenerService } from '../../../../../platform/opener/common/opener.js';
import { IFileService } from '../../../../../platform/files/common/files.js';
import { ICloudProjectsService } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { buildCloudProjectAccessibleText, describeCloudProjectFilesLoaded, describeCloudProjectPreviewLabel } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAccessibility.js';
import { CloudProjectsApiError } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsApiError.js';
import { sanitizeCloudProjectsText, sanitizeGitHubUrl } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsDataModels.js';
import { CloudProjectsLibraryModel } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsOverviewModel.js';
import { filterCloudProjectArtifacts, getCloudProjectArtifactKind } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsOverviewPresentation.js';
import { CloudProjectArtifactPresentation, describeCloudProjectArtifactNotSaved, ICloudProjectArtifact, ICloudProjectArtifactContent } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsOverviewTypes.js';
import { CloudProjectsListStatus } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsPagedModel.js';
import { setCloudProjectAccessibleText } from './cloudProjectsAccessibleText.js';
import { appendIcon, findCloudProjectElements, canRetryListStatus, formatBytes, getListStatusMessage, loadingIcon, relativeTime, singleLine } from './cloudProjectViewUtils.js';
import { IEditorService } from '../../../../../workbench/services/editor/common/editorService.js';

/** The library re-reads on this interval while it is visible. */
const pollIntervalMs = 30_000;

/** Only these types are shown as images inside the view. SVG is never one of them. */
const imageContentTypes = /^image\/(png|jpeg|gif|webp)$/u;

/** The Library of one project: the files its agents saved to the cloud, with a preview. */
export class CloudProjectLibraryView extends Disposable {

	private readonly _model: CloudProjectsLibraryModel;
	private readonly _root: HTMLElement;
	private readonly _renderStore = this._register(new DisposableStore());
	private _query = '';
	private _selectedKey: string | undefined;
	private _preview: { readonly key: string; readonly content?: ICloudProjectArtifactContent; readonly error?: string; readonly loading?: boolean; readonly imageUrl?: string } | undefined;
	private _lastStatus: CloudProjectsListStatus | undefined;
	private _lastShown: number | undefined;
	private _previewRequest = 0;
	private _showMarkdownSource = false;

	constructor(
		private readonly _container: HTMLElement,
		private readonly _project: ICloudProject,
		@ICloudProjectsService private readonly _cloudProjectsService: ICloudProjectsService,
		@IFileDialogService private readonly _fileDialogService: IFileDialogService,
		@IFileService private readonly _fileService: IFileService,
		@IEditorService private readonly _editorService: IEditorService,
		@IMarkdownRendererService private readonly _markdownRendererService: IMarkdownRendererService,
		@IOpenerService private readonly _openerService: IOpenerService,
	) {
		super();
		this._model = this._register(new CloudProjectsLibraryModel(this._cloudProjectsService.overview, _project));
		this._root = dom.append(_container, dom.$('.cloud-project-view.cloud-project-library'));
		this._root.setAttribute('role', 'region');
		this._root.tabIndex = -1;
		this._root.setAttribute('aria-label', localize('cloudProjects.library.regionLabel', "Library of {0}", singleLine(_project.name)));
		this._register(this._model.onDidChange(() => this._render()));
		this._register({ dispose: () => this._releaseImage() });
		this._register(new CloudProjectsPolling(this._root, pollIntervalMs, () => void this._model.poll()));
		this._render();
		void this._model.refresh();
	}

	focus(): void {
		(findCloudProjectElements(this._root, element => element.tagName === 'INPUT' || element.tagName === 'BUTTON')[0] ?? this._root).focus();
	}

	private _releaseImage(): void {
		if (this._preview?.imageUrl) {
			URL.revokeObjectURL(this._preview.imageUrl);
		}
	}

	private _key(artifact: ICloudProjectArtifact): string {
		return `${artifact.tag}/${artifact.name}`;
	}

	//#region Rendering

	private _render(): void {
		const active = this._root.ownerDocument.activeElement;
		const hadFocus = dom.isHTMLElement(active) && this._root.contains(active);
		const focusedKey = dom.isHTMLElement(active) && hadFocus ? active.dataset.key : undefined;
		const scrollTop = this._container.scrollTop;
		const selection = dom.isHTMLInputElement(active) && this._root.contains(active) ? [active.selectionStart, active.selectionEnd] : undefined;
		this._renderStore.clear();
		dom.clearNode(this._root);

		const header = dom.append(this._root, dom.$('.cloud-project-header'));
		dom.append(header, dom.$('h1.cloud-project-title', undefined, localize('cloudProjects.library.title', "Library")));
		dom.append(header, dom.$('.cloud-project-subtitle', undefined, singleLine(this._project.name)));
		const refresh = dom.append(dom.append(header, dom.$('.cloud-project-header-actions')), dom.$<HTMLButtonElement>('button', { type: 'button' }));
		refresh.className = 'cloud-project-button';
		refresh.dataset.key = 'refresh';
		refresh.textContent = localize('cloudProjects.view.refresh', "Refresh");
		this._renderStore.add(dom.addDisposableListener(refresh, dom.EventType.CLICK, () => void this._model.refresh()));

		const model = this._model;
		const message = getListStatusMessage(model.status, 'library');
		let shown: number | undefined;
		if (message) {
			const box = dom.append(this._root, dom.$('.cloud-project-message'));
			box.setAttribute('role', 'status');
			appendIcon(box, model.status === CloudProjectsListStatus.Loading ? loadingIcon : Codicon.info);
			dom.append(box, dom.$('span', undefined, message));
			if (canRetryListStatus(model.status)) {
				this._button(box, 'retry', localize('cloudProjects.view.retry', "Retry"), () => void model.refresh());
			}
		} else if (model.items.length === 0) {
			const empty = dom.append(this._root, dom.$('.cloud-project-empty'));
			dom.append(empty, dom.$('div.cloud-project-empty-title', undefined, localize('cloudProjects.library.emptyTitle', "No files yet")));
			dom.append(empty, dom.$('div', undefined, localize('cloudProjects.library.emptyDetail', "Files this project's agents save to the cloud show up here.")));
		} else {
			shown = this._renderContent();
		}

		this._container.scrollTop = scrollTop;
		const restored = focusedKey ? findCloudProjectElements(this._root, element => element.dataset.key === focusedKey)[0] : undefined;
		if (hadFocus) {
			// An element that is gone must not drop focus to the page; the view keeps it.
			(restored ?? this._root).focus({ preventScroll: true });
		}
		if (dom.isHTMLInputElement(restored) && selection?.[0] !== null && selection?.[0] !== undefined) {
			restored.setSelectionRange(selection[0], selection[1] ?? selection[0]);
		}
		this._announce(shown);
	}

	private _button(parent: HTMLElement, key: string, label: string, onClick: () => void, className = 'cloud-project-button'): HTMLButtonElement {
		const button = dom.append(parent, dom.$<HTMLButtonElement>('button', { type: 'button' }));
		button.className = className;
		button.dataset.key = key;
		button.textContent = label;
		this._renderStore.add(dom.addDisposableListener(button, dom.EventType.CLICK, onClick));
		return button;
	}

	/** Returns how many files match the search. */
	private _renderContent(): number {
		const model = this._model;
		const search = dom.append(this._root, dom.$<HTMLInputElement>('input.cloud-project-search', { type: 'search' }));
		search.dataset.key = 'search';
		search.value = this._query;
		search.placeholder = localize('cloudProjects.library.search', "Search by name, folder, or kind");
		search.setAttribute('aria-label', localize('cloudProjects.library.searchLabel', "Search files by name, folder, or kind"));
		this._renderStore.add(dom.addDisposableListener(search, dom.EventType.INPUT, () => {
			this._query = search.value;
			this._render();
		}));

		const matches = filterCloudProjectArtifacts(model.items, this._query);
		const body = dom.append(this._root, dom.$('.cloud-project-library-body'));
		const listPane = dom.append(body, dom.$('.cloud-project-library-list'));
		if (matches.length === 0) {
			dom.append(listPane, dom.$('.cloud-project-empty', undefined, localize('cloudProjects.library.noMatch', "No matching files")));
		} else {
			const list = dom.append(listPane, dom.$('ul.cloud-project-list'));
			list.setAttribute('aria-label', localize('cloudProjects.library.listLabel', "Files"));
			for (const artifact of matches) {
				this._renderArtifact(list, artifact);
			}
		}
		if (model.hasMore) {
			dom.append(listPane, dom.$('.cloud-project-note', undefined, localize('cloudProjects.library.showing', "Showing {0} files. Load more to search the rest.", model.items.length)));
			this._button(listPane, 'more', model.loadingMore ? localize('cloudProjects.view.loadingMore', "Loading…") : model.loadMoreFailed ? localize('cloudProjects.view.retryMore', "Couldn't Load More. Retry") : localize('cloudProjects.view.loadMore', "Load More"), () => void this._loadMore());
		}
		this._renderPreview(dom.append(body, dom.$('.cloud-project-library-preview')));
		return matches.length;
	}

	private _renderArtifact(list: HTMLElement, artifact: ICloudProjectArtifact): void {
		const key = this._key(artifact);
		const name = singleLine(sanitizeCloudProjectsText(artifact.name)) || localize('cloudProjects.library.unnamed', "Unnamed file");
		const kind = getCloudProjectArtifactKind(artifact);
		let stateText: string | undefined;
		if (artifact.state === 'missing') {
			stateText = describeCloudProjectArtifactNotSaved(artifact.reason, artifact.maxBytes !== undefined ? formatBytes(artifact.maxBytes) : undefined);
		} else if (artifact.state === 'reported') {
			stateText = localize('cloudProjects.library.reported', "Reported");
		}
		const details = [kind, artifact.size !== undefined ? formatBytes(artifact.size) : undefined, relativeTime(artifact.updatedAt ?? artifact.createdAt), stateText].filter((part): part is string => !!part);

		const item = dom.append(list, dom.$('li.cloud-project-row'));
		const row = dom.append(item, dom.$<HTMLButtonElement>('button', { type: 'button' }));
		row.className = 'cloud-project-row-button';
		row.dataset.key = `file:${key}`;
		row.setAttribute('aria-label', [name, ...details].join(', '));
		row.setAttribute('aria-pressed', String(this._selectedKey === key));
		if (this._selectedKey === key) {
			row.classList.add('selected');
		}
		appendIcon(row, artifact.state === 'missing' ? Codicon.warning : Codicon.file);
		const text = dom.append(row, dom.$('span.cloud-project-row-text'));
		dom.append(text, dom.$('span.cloud-project-row-title', undefined, name));
		dom.append(text, dom.$('span.cloud-project-row-detail', undefined, details.join(' · ')));
		if (artifact.state !== 'missing') {
			this._renderStore.add(dom.addDisposableListener(row, dom.EventType.CLICK, () => void this._select(artifact)));
		} else {
			row.disabled = false;
			row.setAttribute('aria-disabled', 'true');
		}
	}

	private _renderPreview(pane: HTMLElement): void {
		pane.setAttribute('role', 'region');
		pane.setAttribute('aria-label', describeCloudProjectPreviewLabel(this._selectedName()));
		const preview = this._preview;
		if (!preview || preview.key !== this._selectedKey) {
			dom.append(pane, dom.$('.cloud-project-note', undefined, localize('cloudProjects.library.selectFile', "Select a file to preview it.")));
			return;
		}
		if (preview.loading) {
			const box = dom.append(pane, dom.$('.cloud-project-message'));
			appendIcon(box, loadingIcon);
			dom.append(box, dom.$('span', undefined, localize('cloudProjects.library.loadingPreview', "Loading the file…")));
			return;
		}
		if (preview.error) {
			const box = dom.append(pane, dom.$('.cloud-project-message'));
			appendIcon(box, Codicon.error);
			dom.append(box, dom.$('span', undefined, preview.error));
			return;
		}
		const content = preview.content;
		if (!content) {
			return;
		}
		if (preview.imageUrl) {
			const image = dom.append(pane, dom.$<HTMLImageElement>('img.cloud-project-preview-image'));
			image.src = preview.imageUrl;
			image.alt = localize('cloudProjects.library.imageAlt', "Preview of the selected image");
			this._button(pane, 'copy-image', localize('cloudProjects.library.copyImage', "Copy Image"), () => void this._copyImage(content));
		} else if (content.text !== undefined) {
			if (content.presentation === CloudProjectArtifactPresentation.Markdown) {
				this._button(pane, 'markdown-toggle', this._showMarkdownSource ? localize('cloudProjects.library.showRendered', "Show Rendered") : localize('cloudProjects.library.showSource', "Show Source"), () => {
					this._showMarkdownSource = !this._showMarkdownSource;
					this._render();
				});
			}
			if (content.presentation === CloudProjectArtifactPresentation.Markdown && !this._showMarkdownSource) {
				this._renderMarkdown(pane, content.text);
				this._button(pane, 'save', localize('cloudProjects.library.saveAs', "Save As…"), () => void this._save(content));
				return;
			}
			// Text and HTML are shown as plain source; HTML is never rendered.
			const pre = dom.append(pane, dom.$('pre.cloud-project-preview-text'));
			pre.tabIndex = 0;
			pre.setAttribute('aria-label', localize('cloudProjects.library.textLabel', "File contents"));
			pre.textContent = content.text;
			const fileText = content.text;
			setCloudProjectAccessibleText(pre, `preview:${preview.key}`, () => buildCloudProjectAccessibleText(this._selectedName() ?? '', fileText));
		} else {
			dom.append(pane, dom.$('.cloud-project-note', undefined, localize('cloudProjects.library.noPreview', "This type of file can't be previewed. Save it to open it.")));
		}
		this._button(pane, 'save', localize('cloudProjects.library.saveAs', "Save As…"), () => void this._save(content));
	}

	/** Markdown goes through the sanitizing renderer: raw HTML is shown as text, command links are not trusted and no image is loaded. */
	private _renderMarkdown(pane: HTMLElement, text: string): void {
		const container = dom.append(pane, dom.$('.cloud-project-markdown'));
		container.tabIndex = 0;
		container.setAttribute('aria-label', localize('cloudProjects.library.markdownLabel', "Rendered file contents"));
		setCloudProjectAccessibleText(container, 'preview:markdown', () => buildCloudProjectAccessibleText(this._selectedName() ?? '', text));
		const rendered = this._markdownRendererService.render({ value: text, isTrusted: false, supportHtml: false }, {
			// An image in the file would be a request to a server the file chose, so none is loaded.
			transformUri: (href, kind) => kind === 'image' ? '' : href,
			sanitizerConfig: { replaceWithPlaintext: true, remoteImageIsAllowed: () => false },
			// Only GitHub addresses are opened, and in the browser.
			actionHandler: link => {
				const url = sanitizeGitHubUrl(link);
				if (url) {
					void this._openerService.open(url, { openExternal: true });
				}
				return Promise.resolve(false);
			},
		});
		this._renderStore.add(rendered);
		container.appendChild(rendered.element);
	}

	//#endregion

	//#region Actions

	private async _select(artifact: ICloudProjectArtifact): Promise<void> {
		const key = this._key(artifact);
		const request = ++this._previewRequest;
		this._selectedKey = key;
		this._releaseImage();
		this._preview = { key, loading: true };
		this._render();
		try {
			const content = await this._cloudProjectsService.overview.downloadArtifact(artifact);
			if (request !== this._previewRequest) {
				return;
			}
			const imageUrl = content.presentation === CloudProjectArtifactPresentation.Image && imageContentTypes.test(content.contentType)
				? URL.createObjectURL(new Blob([content.bytes as BlobPart], { type: content.contentType }))
				: undefined;
			this._preview = { key, content, imageUrl };
			status(localize('cloudProjects.library.previewReady', "Preview of {0} is ready.", this._selectedName() ?? ''));
		} catch (error) {
			if (request !== this._previewRequest) {
				return;
			}
			// Only messages written here are shown; service text is not.
			this._preview = {
				key,
				error: error instanceof CloudProjectsApiError && error.code === 'content_too_large'
					? localize('cloudProjects.library.tooLarge', "This file is too large to open here. It can't be previewed.")
					: error instanceof CloudProjectsApiError && error.code === 'artifact_changed'
						? localize('cloudProjects.library.changed', "This file changed. Refresh and try again.")
						: localize('cloudProjects.library.openFailed', "Couldn't open the file."),
			};
			alert(this._preview.error!);
		}
		this._render();
	}

	private async _copyImage(content: ICloudProjectArtifactContent): Promise<void> {
		try {
			const view = dom.getWindow(this._root);
			await view.navigator.clipboard.write([new ClipboardItem({ [content.contentType]: new Blob([content.bytes as BlobPart], { type: content.contentType }) })]);
			status(localize('cloudProjects.library.copied', "Image copied."));
		} catch {
			alert(localize('cloudProjects.library.copyFailed', "Couldn't copy the image."));
		}
	}

	private async _save(content: ICloudProjectArtifactContent): Promise<void> {
		const artifact = this._model.items.find(item => this._key(item) === this._selectedKey);
		if (!artifact) {
			return;
		}
		try {
			const target = await this._fileDialogService.showSaveDialog({ title: localize('cloudProjects.library.save', "Save File"), defaultUri: URI.file(artifact.name.replace(/[\\/]/gu, '_')) });
			if (!target) {
				return;
			}
			await this._fileService.writeFile(target, VSBuffer.wrap(content.bytes));
			status(localize('cloudProjects.library.saved', "File saved."));
			if (content.presentation === CloudProjectArtifactPresentation.Image) {
				await this._editorService.openEditor({ resource: target });
			}
		} catch {
			alert(localize('cloudProjects.library.saveFailed', "Couldn't save the file."));
		}
	}

	//#endregion

	/** Only a Load More the person asked for is announced; files that arrive from a refresh are not. */
	private async _loadMore(): Promise<void> {
		const before = this._model.items.length;
		await this._model.loadMore();
		const message = describeCloudProjectFilesLoaded(before, this._model.items.length);
		if (message) {
			status(message);
		}
	}

	private _selectedName(): string | undefined {
		const artifact = this._model.items.find(item => this._key(item) === this._selectedKey);
		return artifact ? singleLine(sanitizeCloudProjectsText(artifact.name)) : undefined;
	}

	private _announce(shown: number | undefined): void {
		const model = this._model;
		if (model.status !== this._lastStatus) {
			this._lastStatus = model.status;
			if (model.status === CloudProjectsListStatus.Ready) {
				status(localize('cloudProjects.library.loaded', "Library loaded."));
			} else if (canRetryListStatus(model.status) || model.status === CloudProjectsListStatus.NoAccess || model.status === CloudProjectsListStatus.NotFound) {
				alert(getListStatusMessage(model.status, 'library') ?? '');
			}
		}
		// Search results are announced when the count changes, not for every poll.
		if (shown !== undefined && shown !== this._lastShown) {
			if (this._lastShown !== undefined && this._query) {
				status(shown === 0 ? localize('cloudProjects.library.noMatch', "No matching files") : localize('cloudProjects.library.results', "{0} files match", shown));
			}
			this._lastShown = shown;
		}
	}
}
