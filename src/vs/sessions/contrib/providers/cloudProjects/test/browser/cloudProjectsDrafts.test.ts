/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { mainWindow } from '../../../../../../base/browser/window.js';
import { DeferredPromise, timeout } from '../../../../../../base/common/async.js';
import { Emitter, Event } from '../../../../../../base/common/event.js';
import { mock } from '../../../../../../base/test/common/mock.js';
import { runWithFakedTimers } from '../../../../../../base/test/common/timeTravelScheduler.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../base/test/common/utils.js';
import { IContextMenuService, IContextViewService } from '../../../../../../platform/contextview/browser/contextView.js';
import { IDialogService } from '../../../../../../platform/dialogs/common/dialogs.js';
import { TestInstantiationService } from '../../../../../../platform/instantiation/test/common/instantiationServiceMock.js';
import { INotificationService } from '../../../../../../platform/notification/common/notification.js';
import { IOpenerService } from '../../../../../../platform/opener/common/opener.js';
import { IQuickInputService } from '../../../../../../platform/quickinput/common/quickInput.js';
import { IDefaultAccountService } from '../../../../../../platform/defaultAccount/common/defaultAccount.js';
import { ICloudProjectsService } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';
import { CloudProjectAutomationsMock } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutomationsMock.js';
import { ICloudProjectTriggerCatalogEntry, ICloudProjectTriggerValidation } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsAutomationsTypes.js';
import { IInstantiationService } from '../../../../../../platform/instantiation/common/instantiation.js';
import { CloudProjectsMockDataClient } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsMockDataClient.js';
import { CloudProjectAutomationForm } from '../../browser/cloudProjectAutomationForm.js';
import { CloudProjectAutomationsView } from '../../browser/cloudProjectAutomationsView.js';
import { CloudProjectInboxView } from '../../browser/cloudProjectInboxView.js';
import { CloudProjectsDraftsService, ICloudProjectsDraftsService } from '../../browser/cloudProjectsDraftsService.js';
import { ICloudProjectsInboxCountsService } from '../../browser/cloudProjectsInboxCounts.js';
import { findCloudProjectElements } from '../../browser/cloudProjectViewUtils.js';

const project: ICloudProject = {
	projectId: 'project-aster', name: 'Aster', createdAt: '', updatedAt: '',
	repositories: { mode: 'selected', repositories: [{ repositoryId: '981234', fullName: 'octo/aster-editor' }] },
};

function type(input: HTMLInputElement | HTMLTextAreaElement, value: string): void {
	input.value = value;
	input.dispatchEvent(new mainWindow.Event('input', { bubbles: true }));
}

/** Resolves once `find` returns a value, re-checking whenever the document changes. */
function waitFor<T>(find: () => T | undefined): Promise<T> {
	return new Promise(resolve => {
		const observer = new MutationObserver(check);
		function check(): void {
			const found = find();
			if (found) {
				observer.disconnect();
				resolve(found);
			}
		}
		observer.observe(document.body, { subtree: true, childList: true, attributes: true, characterData: true });
		check();
	});
}

suite('Cloud Projects drafts', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	function createContainer(): HTMLElement {
		const container = document.createElement('div');
		document.body.appendChild(container);
		store.add({ dispose: () => container.remove() });
		return container;
	}

	test('the store keeps drafts per project, page and item, and drops those of projects that are gone', () => {
		const drafts = new CloudProjectsDraftsService();
		drafts.set('a', 'inbox', '1', { version: 'v1', value: 'one' });
		drafts.set('a', 'inbox', '2', { version: 'v1', value: 'two' });
		drafts.set('b', 'inbox', '1', { version: 'v1', value: 'other project' });
		drafts.delete('a', 'inbox', '2');
		drafts.retainProjects(new Set(['a']));
		assert.deepStrictEqual({
			kept: drafts.get('a', 'inbox', '1'),
			deleted: drafts.get('a', 'inbox', '2'),
			otherProject: drafts.get('b', 'inbox', '1'),
			otherPage: drafts.get('a', 'automationForm', '1'),
		}, { kept: { version: 'v1', value: 'one' }, deleted: undefined, otherProject: undefined, otherPage: undefined });
		drafts.clear();
		assert.strictEqual(drafts.get('a', 'inbox', '1'), undefined);
	});

	suite('Inbox', () => {

		function createView(drafts: ICloudProjectsDraftsService, container: HTMLElement, provider = new CloudProjectsMockDataClient()): CloudProjectInboxView {
			const service = new class extends mock<ICloudProjectsService>() {
				override readonly data = provider;
				override readonly model = new class extends mock<ICloudProjectsService['model']>() { override async refresh() { } };
			};
			return store.add(new CloudProjectInboxView(container, project, service, new class extends mock<IOpenerService>() { }, new class extends mock<INotificationService>() { override info() { return undefined!; } }, drafts, new class extends mock<ICloudProjectsInboxCountsService>() { override report() { } }));
		}

		function findReply(container: HTMLElement): HTMLTextAreaElement | undefined {
			return findCloudProjectElements(container, element => element.dataset.focusKey === 'inbox-question:reply')[0] as HTMLTextAreaElement | undefined;
		}

		test('a reply that was not sent is still there after the page was closed and opened again', async () => {
			const drafts = new CloudProjectsDraftsService();
			const firstContainer = createContainer();
			const first = createView(drafts, firstContainer);
			type(await waitFor(() => findReply(firstContainer)), 'Please use the docs scheme');
			first.dispose();

			const secondContainer = createContainer();
			createView(drafts, secondContainer);
			assert.strictEqual((await waitFor(() => findReply(secondContainer))).value, 'Please use the docs scheme');
		});

		test('a reply is not brought back for a request that was replaced in the meantime', async () => {
			const drafts = new CloudProjectsDraftsService();
			const firstContainer = createContainer();
			const first = createView(drafts, firstContainer);
			type(await waitFor(() => findReply(firstContainer)), 'Please use the docs scheme');
			first.dispose();

			const provider = new CloudProjectsMockDataClient();
			const list = provider.listInboxEntries.bind(provider);
			provider.listInboxEntries = async (projectId, state) => {
				const page = await list(projectId, state);
				return { ...page, items: page.items.map(item => ({ ...item, requestId: `${item.requestId}-newer` })) };
			};
			const secondContainer = createContainer();
			createView(drafts, secondContainer, provider);
			assert.strictEqual((await waitFor(() => findReply(secondContainer))).value, '');
		});

		test('a reply that was sent is not brought back', async () => {
			const drafts = new CloudProjectsDraftsService();
			const firstContainer = createContainer();
			const first = createView(drafts, firstContainer);
			type(await waitFor(() => findReply(firstContainer)), 'Please use the docs scheme');
			findCloudProjectElements(firstContainer, element => element.dataset.focusKey === 'inbox-question:sendReply')[0].click();
			await waitFor(() => findReply(firstContainer)?.value === '' ? true : undefined);
			first.dispose();

			const secondContainer = createContainer();
			createView(drafts, secondContainer);
			assert.strictEqual((await waitFor(() => findReply(secondContainer))).value, '');
		});
	});

	suite('Automations', () => {

		function createForm(container: HTMLElement, draft: ReturnType<CloudProjectAutomationForm['getDraft']> | undefined, catalog: readonly ICloudProjectTriggerCatalogEntry[] = [], validateTriggers?: () => Promise<ICloudProjectTriggerValidation>): CloudProjectAutomationForm {
			const instantiationService = store.add(new TestInstantiationService());
			instantiationService.stub(IContextViewService, new class extends mock<IContextViewService>() { });
			return store.add(instantiationService.createInstance(CloudProjectAutomationForm, container, project, undefined, undefined, { save: async () => { }, cancel: () => { }, getTriggerCatalog: async () => catalog, validateTriggers } as never, draft));
		}

		function findInput(container: HTMLElement, label: string): HTMLInputElement | undefined {
			return findCloudProjectElements(container, element => element.getAttribute('aria-label') === label)[0] as HTMLInputElement | undefined;
		}

		test('the form is filled in again from its draft', () => {
			const firstContainer = createContainer();
			const first = createForm(firstContainer, undefined);
			const name = findInput(firstContainer, 'Name')!;
			type(name, 'Nightly review');
			type(findInput(firstContainer, 'Instructions')!, 'Review what changed last night');
			const draft = first.getDraft();

			const secondContainer = createContainer();
			createForm(secondContainer, draft);
			assert.deepStrictEqual({
				name: draft.name, prompt: draft.prompt,
				restored: [findInput(secondContainer, 'Name')!.value, findInput(secondContainer, 'Instructions')!.value],
			}, { name: 'Nightly review', prompt: 'Review what changed last night', restored: ['Nightly review', 'Review what changed last night'] });
		});

		suite('event picker', () => {

			const catalog: readonly ICloudProjectTriggerCatalogEntry[] = [
				{ event: 'issues', label: 'Issues', actions: ['opened', 'labeled', 'unlabeled'], conclusions: new Map() },
				{ event: 'pull_request', label: 'Pull requests', actions: ['opened', 'closed', 'labeled'], conclusions: new Map() },
				{ event: 'workflow_run', label: 'Workflow runs', actions: ['requested', 'completed'], conclusions: new Map([['workflow_run.completed', ['success', 'failure']]]) },
			];

			async function openPicker(validateTriggers?: () => Promise<ICloudProjectTriggerValidation>) {
				const container = createContainer();
				const form = createForm(container, undefined, catalog, validateTriggers);
				await waitFor(() => findInput(container, 'Event'));
				const select = (label: string) => findCloudProjectElements(container, element => element.tagName === 'SELECT' && element.getAttribute('aria-label') === label)[0] as HTMLSelectElement;
				return {
					form, select,
					input: (label: string) => findInput(container, label)!,
					choose: (label: string, value: string) => {
						select(label).value = value;
						select(label).dispatchEvent(new mainWindow.Event('change', { bubbles: true }));
					},
					click: (label: string) => findCloudProjectElements(container, element => element.classList.contains('monaco-button') && element.textContent === label)[0].click(),
					add: () => findCloudProjectElements(container, element => element.textContent === 'Add Event Trigger')[0].click(),
					errors: () => findCloudProjectElements(container, element => element.classList.contains('form-error')).map(element => element.textContent).filter(text => text),
				};
			}

			test('adds the chosen action with its own filters, and none from fields that are hidden', async () => {
				const { form, input, choose, add } = await openPicker();
				choose('Action', 'labeled');
				type(input('Labels, separated by commas'), 'bug, docs');
				add();
				choose('Action', 'opened');
				add();
				choose('Event', 'pull_request');
				choose('Draft pull requests', 'false');
				choose('Action', 'closed');
				choose('Merged', 'false');
				add();
				choose('Event', 'issues');
				add();
				assert.deepStrictEqual(form.getDraft().eventTriggers, [
					{ kind: 'event', event: 'issues.labeled', filters: { labels: ['bug', 'docs'] } },
					{ kind: 'event', event: 'issues.opened', filters: {} },
					{ kind: 'event', event: 'pull_request.closed', filters: { merged: false, draft: false } },
					{ kind: 'event', event: 'issues.opened', filters: {} },
				]);
			});

			test('starts at the first action of a newly chosen event', async () => {
				const { select, choose } = await openPicker();
				choose('Action', 'labeled');
				const before = select('Action').value;
				choose('Event', 'pull_request');
				assert.deepStrictEqual({ before, after: select('Action').value, offered: [...select('Action').options].map(option => option.value) }, { before: 'labeled', after: 'opened', offered: ['opened', 'closed', 'labeled'] });
			});

			test('keeps the chosen conclusions while another action is looked at, and adds them only where they apply', async () => {
				const { form, select, choose, add } = await openPicker();
				choose('Event', 'workflow_run');
				choose('Action', 'completed');
				select('Conclusions (required): choose at least one').options[1].selected = true;
				choose('Action', 'requested');
				add();
				choose('Action', 'completed');
				add();
				assert.deepStrictEqual(form.getDraft().eventTriggers, [
					{ kind: 'event', event: 'workflow_run.requested', filters: {} },
					{ kind: 'event', event: 'workflow_run.completed', filters: { conclusions: ['failure'] } },
				]);
			});

			test('the item labels error goes once the labels are right, and does not stay after adding', async () => {
				const { form, input, add, errors } = await openPicker();
				const itemLabels = input('Item labels: separate labels with commas and groups with semicolons; start a label with ! to require its absence');
				type(itemLabels, '!');
				add();
				const refused = { errors: errors(), added: form.getDraft().eventTriggers.length };
				type(itemLabels, '!; bug');
				const stillWrong = errors();
				type(itemLabels, '!wontfix');
				const corrected = errors();
				add();
				assert.deepStrictEqual({ refused, stillWrong, corrected, after: errors(), added: form.getDraft().eventTriggers }, {
					refused: { errors: ['Write a label after the !.'], added: 0 },
					stillWrong: ['Write a label after the !.'],
					corrected: [],
					after: [],
					added: [{ kind: 'event', event: 'issues.opened', filters: { itemLabels: [['!wontfix']] } }],
				});
			});

			test('an answer about triggers that were removed in the meantime is not shown', () => runWithFakedTimers({}, async () => {
				const answer = new DeferredPromise<ICloudProjectTriggerValidation>();
				let checks = 0;
				const { add, click, errors } = await openPicker(() => {
					checks++;
					return answer.p;
				});
				add();
				await timeout(1000);
				click('Remove');
				await timeout(1000);
				answer.error(new Error('This trigger is not valid.'));
				await timeout(0);
				assert.deepStrictEqual({ checks, errors: errors() }, { checks: 1, errors: [] });
			}));
		});

		function createView(drafts: ICloudProjectsDraftsService, container: HTMLElement): CloudProjectAutomationsView {
			const instantiationService = store.add(new TestInstantiationService());
			const change = store.add(new Emitter<void>());
			instantiationService.stub(IInstantiationService, instantiationService);
			instantiationService.stub(ICloudProjectsService, new class extends mock<ICloudProjectsService>() {
				override readonly automations = new CloudProjectAutomationsMock();
				override readonly model = new class extends mock<ICloudProjectsService['model']>() {
					override readonly onDidChange = change.event;
					override get writable() { return true; }
					override get state() { return { kind: 'ready' as const, projects: [project], shared: [], sharedUnavailable: false, sharedTruncated: false, writable: true }; }
				};
			});
			instantiationService.stub(IDialogService, new class extends mock<IDialogService>() { });
			instantiationService.stub(INotificationService, new class extends mock<INotificationService>() { });
			instantiationService.stub(IOpenerService, new class extends mock<IOpenerService>() { });
			instantiationService.stub(IContextMenuService, new class extends mock<IContextMenuService>() { });
			instantiationService.stub(IContextViewService, new class extends mock<IContextViewService>() { });
			instantiationService.stub(IQuickInputService, new class extends mock<IQuickInputService>() { });
			instantiationService.stub(IDefaultAccountService, new class extends mock<IDefaultAccountService>() { override async getDefaultAccount() { return null; } override readonly onDidChangeDefaultAccount = Event.None; });
			instantiationService.stub(ICloudProjectsDraftsService, drafts);
			return store.add(instantiationService.createInstance(CloudProjectAutomationsView, container, project));
		}

		test('a new automation that was not saved is open again when the page is shown again, and not after it was cancelled', async () => {
			const drafts = new CloudProjectsDraftsService();
			const firstContainer = createContainer();
			const first = createView(drafts, firstContainer);
			findCloudProjectElements(firstContainer, element => element.textContent === 'New Automation')[0].click();
			type(await waitFor(() => findInput(firstContainer, 'Name')), 'Nightly review');
			first.dispose();

			const secondContainer = createContainer();
			const second = createView(drafts, secondContainer);
			const restored = await waitFor(() => findInput(secondContainer, 'Name'));
			assert.strictEqual(restored.value, 'Nightly review');
			findCloudProjectElements(secondContainer, element => element.textContent === 'Cancel')[0].click();
			second.dispose();

			assert.strictEqual(drafts.get('project-aster', 'automationForm', 'form'), undefined);
		});
		test('a form that is brought back does not take the focus from where the person is typing', async () => {
			const results: boolean[] = [];
			for (const edit of [false, true]) {
				const drafts = new CloudProjectsDraftsService();
				const firstContainer = createContainer();
				const first = createView(drafts, firstContainer);
				const opener = await waitFor(() => findCloudProjectElements(firstContainer, element => element.textContent === (edit ? 'Edit' : 'New Automation'))[0]);
				opener.click();
				type(await waitFor(() => findInput(firstContainer, 'Name')), 'Nightly review');
				first.dispose();

				const outside = document.createElement('input');
				document.body.appendChild(outside);
				store.add({ dispose: () => outside.remove() });
				outside.focus();
				const secondContainer = createContainer();
				createView(drafts, secondContainer);
				await waitFor(() => findInput(secondContainer, 'Name'));
				results.push(mainWindow.document.activeElement === outside);
			}
			assert.deepStrictEqual(results, [true, true]);
		});
	});
});
