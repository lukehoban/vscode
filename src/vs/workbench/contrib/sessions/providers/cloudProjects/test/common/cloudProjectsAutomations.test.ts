/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { CloudProjectsApiClient, type CloudProjectsFetch } from '../../common/cloudProjectsApi.js';
import { CloudProjectsApiError } from '../../common/cloudProjectsApiError.js';
import { buildCloudProjectAutomationSaveBody, CloudProjectAutomationsClient, parseTriggerValidation, type ICloudProjectAutomationsProvider } from '../../common/cloudProjectsAutomationsClient.js';
import { CloudProjectAutomationsMock } from '../../common/cloudProjectsAutomationsMock.js';
import { buildCloudProjectConclusionsFilter, describeCloudProjectCron, formatCloudProjectItemLabelGroups, parseCloudProjectItemLabelsText, readCloudProjectItemLabelGroups, supportsCloudProjectItemLabels, withCloudProjectItemLabels, CloudProjectAutomationsModel, isCloudProjectAutomationCreatedBy, isCloudProjectAutomationMember, CloudProjectCredentialWriteStatus, validateCloudProjectCredential, describeCloudProjectTrigger, canStopCloudProjectAutomationRun, shouldRestoreFocusAfterMenu, getCloudProjectRunOutputLabel, validateCloudProjectAutomationInput, validateCloudProjectCron } from '../../common/cloudProjectsAutomationsModel.js';
import { diffCloudProjectListValues, parseCloudProjectAutomationCredentials, isVisibleAutomationTag, parseCloudProjectAutomation, parseCloudProjectAutomationModels, parseCloudProjectAutomationSelection, withCloudProjectScheduleCron, parseCloudProjectTriggerCatalog, parseCloudProjectAutomationRevisions, parseCloudProjectAutomationUsage, parseCloudProjectAutomationRun, parseCloudProjectAutomationRunOutputs, classifyCloudProjectRevision } from '../../common/cloudProjectsAutomationsTypes.js';
import { describeCloudProjectRunProblem, isCloudProjectRunFailure } from '../../common/cloudProjectsRunOutcomes.js';
import { CloudProjectsWriteStatus, type ICloudProjectsWriteUi } from '../../common/cloudProjectsWriteRunner.js';

class TestUi implements ICloudProjectsWriteUi {
	readonly errors: string[] = [];
	async confirmRetryAfterUnknownOutcome(): Promise<boolean> {
		return false;
	}
	showError(message: string): void {
		this.errors.push(message);
	}
}

interface IRequest { readonly method: string; readonly url: string; readonly body: unknown }

function json(body: unknown, status = 200): Response {
	return new Response(JSON.stringify(body), { status });
}

function createClient(respond: (request: IRequest) => Response) {
	const requests: IRequest[] = [];
	const fetcher: CloudProjectsFetch = async (input, init) => {
		const request = { method: init?.method ?? 'GET', url: String(input).replace('https://api.github.com/takeoff/api/v1/', ''), body: init?.body ? JSON.parse(String(init.body)) : undefined };
		requests.push(request);
		return respond(request);
	};
	return { client: new CloudProjectAutomationsClient(new CloudProjectsApiClient(async () => 'token', fetcher)), requests };
}

const rawAutomation = { id: 'a1', name: 'Weekly', repositoryId: 7, enabled: true, generation: 3, revisionId: 'rev', triggers: [], tags: ['project:x', 'ops'], activeRuns: { running: 0, queued: 0, complete: true } };

suite('Cloud Projects automations', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('validates cron expressions and the input', () => {
		assert.strictEqual(validateCloudProjectCron('0 9 * * 1'), undefined);
		assert.notStrictEqual(validateCloudProjectCron('not cron'), undefined);
		const errors = validateCloudProjectAutomationInput({ name: ' ', prompt: 'x', repositoryId: '1', enabled: true, triggers: [{ kind: 'schedule', cron: '0 9 * * 1' }, { kind: 'schedule', cron: 'bad' }] });
		assert.deepStrictEqual({ name: errors.name !== undefined, cron: errors.cron.map(e => e !== undefined), hasErrors: errors.hasErrors }, { name: true, cron: [false, true], hasErrors: true });
	});

	test('item labels are read, written and limited', () => {
		const many = Array.from({ length: 17 }, (_, index) => `g${index}`).join(';');
		const wide = Array.from({ length: 17 }, (_, index) => `l${index}`).join(',');
		assert.deepStrictEqual({
			read: readCloudProjectItemLabelGroups([['bug', '!wontfix'], ['docs']]),
			notLists: readCloudProjectItemLabelGroups(['bug']),
			nonString: readCloudProjectItemLabelGroups([['bug', 3]]),
			comma: readCloudProjectItemLabelGroups([['a,b']]),
			tooMany: readCloudProjectItemLabelGroups(Array.from({ length: 17 }, () => ['a'])),
			text: formatCloudProjectItemLabelGroups([['bug', '!wontfix'], ['docs']]),
			parsed: parseCloudProjectItemLabelsText(' bug, !wontfix ; docs ;'),
			empty: parseCloudProjectItemLabelsText(''),
			groups17: parseCloudProjectItemLabelsText(many).error !== undefined,
			labels17: parseCloudProjectItemLabelsText(wide).error !== undefined,
			bang: parseCloudProjectItemLabelsText('!').error !== undefined,
			onlySeparators: [',', ';', ' ; , '].map(text => parseCloudProjectItemLabelsText(text).error !== undefined),
			blank: parseCloudProjectItemLabelsText('  '),
			offered: ['issues.opened', 'issues.labeled', 'pull_request.unlabeled', 'workflow_run.completed', 'workflow_job.completed', 'check_run.completed', 'check_run.created', 'check_suite.requested', 'workflow_run.requested', 'push'].map(supportsCloudProjectItemLabels),
			keepsOthers: withCloudProjectItemLabels({ merged: true, itemLabels: [['x']], extra: { a: 1 } }, [['y']]),
			cleared: withCloudProjectItemLabels({ merged: true, itemLabels: [['x']] }, []),
		}, {
			read: [['bug', '!wontfix'], ['docs']], notLists: undefined, nonString: undefined, comma: undefined, tooMany: undefined,
			text: 'bug, !wontfix; docs', parsed: { groups: [['bug', '!wontfix'], ['docs']] }, empty: { groups: [] },
			groups17: true, labels17: true, bang: true, onlySeparators: [true, true, true], blank: { groups: [] },
			offered: [true, true, true, true, true, true, false, false, false, false],
			keepsOthers: { merged: true, extra: { a: 1 }, itemLabels: [['y']] }, cleared: { merged: true },
		});
	});

	test('an item label rule that cannot be edited is described and sent back unchanged', () => {
		const odd = { kind: 'event' as const, event: 'issues.opened', filters: { itemLabels: [['a,b']] } };
		const body = buildCloudProjectAutomationSaveBody({ commandId: 'c', definitionId: 'd', projectId: 'p', input: { name: 'Weekly', prompt: 'x', repositoryId: '7', enabled: true, triggers: [odd] } });
		assert.deepStrictEqual({ text: describeCloudProjectTrigger(odd), sent: JSON.stringify(body).includes('"itemLabels":[["a,b"]]') }, { text: 'issues.opened (other item label rules)', sent: true });
	});

	test('schedules are described in UTC and the sample dates follow the clock', async () => {
		const mock = new CloudProjectAutomationsMock(() => Date.UTC(2031, 4, 14, 12));
		const [automation] = (await mock.listAutomations(['981234'])).automations;
		assert.deepStrictEqual({
			text: describeCloudProjectCron('0 9 * * 1').endsWith('(UTC)'),
			strayFullStop: describeCloudProjectCron('0 9 * * 1').includes('.'),
			invalid: describeCloudProjectCron('nonsense'),
			lastRun: automation.lastRun?.createdAt,
		}, { text: true, strayFullStop: false, invalid: 'nonsense', lastRun: '2031-05-12T09:00:00.000Z' });
	});

	test('lists are compared item by item', () => {
		assert.deepStrictEqual({
			changed: diffCloudProjectListValues('["a","b","c"]', '["a","c","d"]'),
			same: diffCloudProjectListValues('["a"]', '["a"]'),
			objects: diffCloudProjectListValues('[{"x":1,"y":2}]', '[{"y":2,"x":1},{"z":3}]'),
			reordered: diffCloudProjectListValues('["a","b","c"]', '["c","a","b"]'),
			duplicates: diffCloudProjectListValues('["a","a"]', '["a"]'),
			text: diffCloudProjectListValues('hello', 'world'),
			unavailable: diffCloudProjectListValues(undefined, '["a"]'),
		}, {
			changed: { removed: ['b'], added: ['d'], unchanged: 2, reordered: false },
			same: { removed: [], added: [], unchanged: 1, reordered: false },
			reordered: { removed: [], added: [], unchanged: 3, reordered: true },
			objects: { removed: [], added: ['{"z":3}'], unchanged: 1, reordered: false },
			duplicates: { removed: ['a'], added: [], unchanged: 1, reordered: false },
			text: undefined,
			unavailable: undefined,
		});
	});

	test('hides bookkeeping tags and tolerates malformed items', () => {
		assert.deepStrictEqual(parseCloudProjectAutomation(rawAutomation)?.tags, ['ops']);
		assert.strictEqual(isVisibleAutomationTag('project:abc'), false);
		assert.strictEqual(parseCloudProjectAutomation('nope'), undefined);
	});

	test('lists per repository, treats a refused repository as partial and pages runs to exhaustion', async () => {
		const { client, requests } = createClient(request => {
			if (request.url.startsWith('repositories/7/automations?')) {
				return json({ items: [rawAutomation], executionEnabled: false });
			}
			if (request.url.startsWith('repositories/8/automations?')) {
				return json({ error: { code: 'forbidden', message: 'No.' } }, 403);
			}
			if (request.url.includes('cursor=c1')) {
				return json({ items: [{ id: 'r2', definitionId: 'a1', state: 'running', origin: { kind: 'cron' } }], exhausted: true });
			}
			return json({ items: [], exhausted: false, nextCursor: 'c1' });
		});
		const list = await client.listAutomations(['7', '8']);
		assert.deepStrictEqual({ names: list.automations.map(a => a.name), partial: list.partial, executionEnabled: list.executionEnabled }, { names: ['Weekly'], partial: true, executionEnabled: false });
		const runs = await client.listRuns('7', 'a1');
		assert.deepStrictEqual({ ids: runs.runs.map(r => r.runId), exhausted: runs.exhausted, requests: requests.length }, { ids: ['r2'], exhausted: true, requests: 4 });
	});

	test('writes send the contract bodies', async () => {
		const { client, requests } = createClient(request => request.url.endsWith('/stop') ? json({ status: 'rejected', phase: 'settled' }) : json({}));
		const automation = parseCloudProjectAutomation(rawAutomation)!;
		await client.setEnabled(automation, false, 'cmd');
		await client.runNow(automation, 'req');
		const result = await client.stopRun(automation, { runId: 'run', automationId: 'a1', revisionId: 'rev', sessionId: 's', state: 'running', origin: 'cron' }, 'stop-cmd');
		await client.dismissProposal({ proposalId: 'p', repositoryId: '7', automationId: '', state: 'pending', etag: '"e"', isNew: true }, 'no');
		assert.deepStrictEqual(requests.map(r => [r.method, r.url, r.body]), [
			['POST', 'repositories/7/automations/a1/enabled', { commandId: 'cmd', expectedGeneration: 3, enabled: false }],
			['POST', 'repositories/7/automations/a1/runs', { requestId: 'req', expectedRevisionId: 'rev', expectedGeneration: 3 }],
			['POST', 'repositories/7/automation-runs/run/stop', { commandId: 'stop-cmd', definitionId: 'a1', revisionId: 'rev', sessionId: 's' }],
			['POST', 'repositories/7/automation-proposals/p/dismiss', { etag: '"e"', reason: 'no' }],
		]);
		assert.strictEqual(result.status, 'rejected');
	});

	test('run now sends the extra instructions only when given, and usage and revisions are read leniently', async () => {
		const { client, requests } = createClient(request => request.url.includes('/usage') ? json({ runs: 4, outputTokens: 'x', aiCreditsNano: 5 })
			: request.url.includes('/revisions?') ? json({ revisions: [{ revisionId: 'r2', baseRevisionId: 'r1', createdAt: 'now', changedFields: ['prompt', 'tags'] }, { nothing: 1 }], nextCursor: 'c', partial: true })
				: json({}));
		const automation = parseCloudProjectAutomation(rawAutomation)!;
		await client.runNow(automation, 'req', 'be brief');
		await client.runNow(automation, 'req2');
		const usage = await client.getUsage(automation, 14);
		const page = await client.listRevisions(automation, 'cur');
		assert.deepStrictEqual({
			bodies: requests.slice(0, 2).map(r => r.body),
			urls: requests.slice(2).map(r => r.url),
			usage,
			page,
		}, {
			bodies: [{ requestId: 'req', prompt: 'be brief', expectedRevisionId: 'rev', expectedGeneration: 3 }, { requestId: 'req2', expectedRevisionId: 'rev', expectedGeneration: 3 }],
			urls: ['repositories/7/automations/a1/usage?days=14', 'repositories/7/automations/a1/revisions?limit=20&cursor=cur'],
			usage: { runs: 4, inputTokens: undefined, cacheReadTokens: undefined, outputTokens: undefined, aiCreditsNano: 5, atLeast: false, notRecordedTurns: undefined },
			page: { revisions: [{ revisionId: 'r2', baseRevisionId: 'r1', createdAt: 'now', changedFields: ['prompt'], fieldsKnown: true, tagsChanged: true }], nextCursor: 'c', partial: true },
		});
	});

	test('the catalog gives conclusions per event and trigger filters are described', () => {
		const catalog = parseCloudProjectTriggerCatalog({ entries: [{ event: 'workflow_run', label: 'Runs', actions: ['completed'] }, { event: 'check_run', supported: false }], conclusions: { 'workflow_run.completed': ['success', 'failure'] } });
		assert.deepStrictEqual({
			catalog,
			text: [
				describeCloudProjectTrigger({ kind: 'event', event: 'pull_request.labeled', filters: { labels: ['bug', 'p1'], draft: false } }),
				describeCloudProjectTrigger({ kind: 'event', event: 'pull_request.closed', filters: { merged: true } }),
			],
		}, {
			catalog: [{ event: 'workflow_run', label: 'Runs', actions: ['completed'], conclusions: new Map([['workflow_run.completed', ['success', 'failure']]]) }],
			text: ['pull_request.labeled (labels: bug, p1; ready for review only)', 'pull_request.closed (merged)'],
		});
	});

	test('a proposal is read with a limit on pages and bytes, and what is cut is said so', async () => {
		const big = 'x'.repeat(600 * 1024);
		let pages = 0;
		const { client } = createClient(request => {
			if (request.url.includes('cursor=')) {
				pages++;
				return json({ changes: { prompt: { before: { text: big, complete: false, nextCursor: 'n' + pages }, after: { text: 'ok', complete: true } } } });
			}
			return json({ id: 'p', comparisonComplete: true, changedFields: ['prompt', 'name'], changes: { prompt: { before: { text: 'a', complete: false, nextCursor: 'n0' }, after: { text: 'ok', complete: true } }, name: { before: { text: 'old', complete: true }, after: { text: 'new', complete: true } } } });
		});
		const detail = await client.getProposal({ proposalId: 'p', repositoryId: '7', automationId: 'a1', state: 'pending', etag: '"e"', isNew: false });
		assert.deepStrictEqual({ truncated: detail.truncated, changes: detail.changes.map(c => [c.field, c.before, c.after]), pages }, { truncated: true, changes: [['prompt', undefined, 'ok'], ['name', 'old', 'new']], pages: 2 });
	});

	test('conclusions are required only for workflow_run.completed', () => {
		assert.deepStrictEqual({
			workflowEmpty: buildCloudProjectConclusionsFilter('workflow_run.completed', []),
			suiteEmpty: buildCloudProjectConclusionsFilter('check_suite.completed', []),
			requiredChecksEmpty: buildCloudProjectConclusionsFilter('pull_request.required_checks_completed', []),
			suiteChosen: buildCloudProjectConclusionsFilter('check_suite.completed', ['failure']),
		}, { workflowEmpty: undefined, suiteEmpty: {}, requiredChecksEmpty: {}, suiteChosen: { conclusions: ['failure'] } });
	});

	test('the catalog offers conclusions for every event and action that has them', () => {
		const catalog = parseCloudProjectTriggerCatalog({ entries: [{ event: 'check_suite', actions: ['completed'] }, { event: 'pull_request', actions: ['opened', 'required_checks_completed'] }], conclusions: { 'check_suite.completed': ['success', 'timed_out'], 'pull_request.required_checks_completed': ['failure', 'success'] } });
		assert.deepStrictEqual(catalog.map(entry => [entry.event, [...entry.conclusions]]), [['check_suite', [['check_suite.completed', ['success', 'timed_out']]]], ['pull_request', [['pull_request.required_checks_completed', ['failure', 'success']]]]]);
	});

	test('a proposal value whose byte count does not match is reported as incomplete', async () => {
		const { client } = createClient(request => request.url.includes('cursor=')
			? json({ changes: { prompt: { before: { text: 'bc' }, after: { text: 'ok', complete: true } } } })
			: json({ id: 'p', comparisonComplete: true, changedFields: ['prompt'], changes: { prompt: { before: { text: 'a', complete: false, bytes: 99, nextCursor: 'n' }, after: { text: 'ok', complete: true } } } }));
		const detail = await client.getProposal({ proposalId: 'p', repositoryId: '7', automationId: 'a1', state: 'pending', etag: '"e"', isNew: false });
		assert.deepStrictEqual({ truncated: detail.truncated, before: detail.changes[0]?.before }, { truncated: true, before: undefined });
	});

	suite('proposal values', () => {
		const proposal = { proposalId: 'p', repositoryId: '7', automationId: 'a1', state: 'pending', etag: '"e"', isNew: false };
		const sha = async (value: string) => Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(value))), b => b.toString(16).padStart(2, '0')).join('');
		const head = (before: unknown) => ({ id: 'p', comparisonComplete: true, changedFields: ['prompt'], changes: { prompt: { before, after: { text: 'new' } } } });

		test('fragments are joined, checked against bytes and digest, and ended by a missing cursor', async () => {
			const whole = 'héllo wörld';
			const digest = await sha(whole);
			const { client } = createClient(request => request.url.includes('cursor=')
				? json({ changes: { prompt: { before: { text: ' wörld', complete: false } } } })
				: json(head({ text: 'héllo', complete: true, bytes: new TextEncoder().encode(whole).length, digest, nextCursor: 'n' })));
			const detail = await client.getProposal(proposal);
			assert.deepStrictEqual({ before: detail.changes[0]?.before, truncated: detail.truncated }, { before: whole, truncated: false });
		});

		test('a wrong digest or an uppercase digest makes the value unreadable', async () => {
			const digest = await sha('abc');
			const read = async (value: object) => (await createClient(() => json(head(value))).client.getProposal(proposal)).changes[0]?.before;
			assert.deepStrictEqual({
				good: await read({ text: 'abc', digest }),
				wrong: await read({ text: 'abd', digest }),
				upper: await read({ text: 'abc', digest: digest.toUpperCase() }),
			}, { good: 'abc', wrong: undefined, upper: undefined });
		});

		test('JSON is parsed only when declared, and a changed base starts the read again', async () => {
			let reads = 0;
			const { client } = createClient(request => {
				if (request.url.includes('cursor=')) {
					return json({ error: { code: 'proposal_base_changed', message: 'changed' } }, 409);
				}
				reads++;
				return json(reads === 1 ? head({ text: '["a"]', encoding: 'json', nextCursor: 'n' }) : { id: 'p', comparisonComplete: true, changedFields: ['tags'], changes: { tags: { before: { text: '["a","project:x"]', encoding: 'json' }, after: { text: '["a","project:x"]', encoding: 'text' } } } });
			});
			const detail = await client.getProposal(proposal);
			assert.deepStrictEqual({ reads, changes: detail.changes.map(c => [c.field, c.json, c.before, c.after]) }, { reads: 2, changes: [['tags', false, undefined, undefined]] });
		});
	});

	suite('run outcomes and membership', () => {
		test('only the outcome decides failure, and codes that are not failures say so', () => {
			const run = (fields: object) => ({ state: 'completed', ...fields });
			assert.deepStrictEqual({
				failed: isCloudProjectRunFailure(run({ outcome: 'failed', code: 'turn_failed' })),
				blockedState: isCloudProjectRunFailure(run({ state: 'blocked' })),
				coalesced: isCloudProjectRunFailure(run({ outcome: 'skipped', code: 'execution_input_coalesced' })),
				busy: isCloudProjectRunFailure(run({ outcome: 'cancelled', code: 'execution_busy_skipped' })),
				superseded: isCloudProjectRunFailure(run({ outcome: 'cancelled', code: 'superseded' })),
				continued: isCloudProjectRunFailure(run({ outcome: 'cancelled', code: 'definition_changed', codeDetail: 'continued' })),
				changed: isCloudProjectRunFailure(run({ outcome: 'cancelled', code: 'definition_changed' })),
				retried: isCloudProjectRunFailure(run({ outcome: 'failed', code: 'turn_failed', retriedBy: 'r2' })),
			}, { failed: true, blockedState: false, coalesced: false, busy: false, superseded: false, continued: false, changed: true, retried: false });
		});

		test('the explanation follows the order and never shows snake_case words', () => {
			const base = { state: 'completed', outcome: 'failed' };
			const texts = {
				start: describeCloudProjectRunProblem({ ...base, startFailureMessage: 'Start said', blockedGuidance: 'Guide', codeDetail: 'owner_stopped', code: 'turn_failed' }),
				guidance: describeCloudProjectRunProblem({ ...base, blockedGuidance: 'Guide', codeDetail: 'owner_stopped', code: 'turn_failed' }),
				detail: describeCloudProjectRunProblem({ ...base, codeDetail: 'owner_stopped', code: 'turn_failed' }),
				code: describeCloudProjectRunProblem({ ...base, codeDetail: 'mystery_detail', code: 'model_selection_rejected' }),
				unknown: describeCloudProjectRunProblem({ ...base, codeDetail: 'mystery_detail', code: 'mystery_code' }),
				completed: describeCloudProjectRunProblem({ state: 'completed', outcome: 'completed' }),
			};
			assert.deepStrictEqual({
				start: texts.start, guidance: texts.guidance, detail: texts.detail, code: texts.code, completed: texts.completed,
				unknownLeaks: /mystery/.test(texts.unknown ?? ''),
				unknownShown: !!texts.unknown,
			}, { start: 'Start said', guidance: 'Guide', detail: 'You stopped it.', code: 'The session refused the model this automation asks for.', completed: undefined, unknownLeaks: false, unknownShown: true });
		});

		test('the run parser reads the failure fields and ignores blocked as a flag', () => {
			const run = parseCloudProjectAutomationRun({ id: 'r', state: 'blocked', blocked: { cause: 'x_y', guidance: 'Do this', actions: ['retry'] }, startFailure: { message: 'No start' }, code: 'turn_failed', codeDetail: 'startup_stalled', retriedBy: 'r2' })!;
			assert.deepStrictEqual({ guidance: run.blockedGuidance, start: run.startFailureMessage, detail: run.codeDetail, retriedBy: run.retriedBy, failure: isCloudProjectRunFailure(run) }, { guidance: 'Do this', start: 'No start', detail: 'startup_stalled', retriedBy: 'r2', failure: false });
		});

		test('an automation of this project stays whatever the preview says, one of another project goes, and one without a project follows the preview', () => {
			const make = (projectId: string | undefined) => parseCloudProjectAutomation({ ...rawAutomation, projectId })!;
			const preview = new Set(['7/a1']);
			const empty = new Set<string>();
			assert.deepStrictEqual({
				ownNotListed: isCloudProjectAutomationMember(make('p1'), 'p1', empty),
				other: isCloudProjectAutomationMember(make('p2'), 'p1', preview),
				noneListed: isCloudProjectAutomationMember(make(undefined), 'p1', preview),
				noneNotListed: isCloudProjectAutomationMember(make(undefined), 'p1', empty),
				noPreview: isCloudProjectAutomationMember(make(undefined), 'p1', undefined),
			}, { ownNotListed: true, other: false, noneListed: true, noneNotListed: false, noPreview: true });
		});

		test('the creator is shown only as "You" when the id is the signed-in user', () => {
			const automation = parseCloudProjectAutomation({ ...rawAutomation, creatorId: 12345 })!;
			assert.deepStrictEqual({
				id: automation.creatorId,
				you: isCloudProjectAutomationCreatedBy(automation, '12345'),
				other: isCloudProjectAutomationCreatedBy(automation, '999'),
				signedOut: isCloudProjectAutomationCreatedBy(automation, undefined),
			}, { id: '12345', you: true, other: false, signedOut: false });
		});
	});

	test('revisions keep long cursors whole, tell created from tags-only and unknown, and usage can be a lower bound', () => {
		const cursor = 'c'.repeat(8000);
		const page = parseCloudProjectAutomationRevisions({
			nextCursor: cursor, revisions: [
				{ revisionId: 'r1', changedFields: ['name', 'prompt', 'tags'] },
				{ revisionId: 'r2', baseRevisionId: 'r1', changedFields: ['tags'] },
				{ revisionId: 'r3', baseRevisionId: 'r2', changedFields: null },
				{ revisionId: 'r4', baseRevisionId: 'r3', changedFields: ['prompt'] },
			]
		});
		const kinds = (partial: boolean) => page.revisions.map(revision => classifyCloudProjectRevision(revision, partial));
		const usage = parseCloudProjectAutomationUsage({ runs: 3, lowerBound: true, turns: { notRecorded: 2 } });
		assert.deepStrictEqual({
			cursor: page.nextCursor === cursor,
			tooLong: parseCloudProjectAutomationRevisions({ nextCursor: 'c'.repeat(8193), revisions: [] }).nextCursor,
			kinds: kinds(false),
			partialKinds: kinds(true),
			atLeast: [usage.atLeast, usage.notRecordedTurns, usage.inputTokens, parseCloudProjectAutomationUsage({ complete: false }).atLeast, parseCloudProjectAutomationUsage({ runs: 1 }).atLeast],
		}, {
			cursor: true,
			tooLong: undefined,
			kinds: ['created', 'tagsOnly', 'unknown', 'changed'],
			partialKinds: ['changed', 'tagsOnly', 'unknown', 'changed'],
			atLeast: [true, 2, undefined, true, false],
		});
	});

	test('active run counts are a lower bound only when the service says they are incomplete', () => {
		const parse = (activeRuns: object) => parseCloudProjectAutomation({ ...rawAutomation, activeRuns })?.activeRuns;
		assert.deepStrictEqual([parse({ running: 2, queued: 1, complete: false }), parse({ running: 1, complete: true })], [{ running: 2, queued: 1, complete: false }, { running: 1, queued: 0, complete: true }]);
	});

	test('a run with the prompt_delivered state and a completed outcome is finished and cannot be stopped', () => {
		const run = parseCloudProjectAutomationRun({ id: 'r', definitionId: 'a', revisionId: 'v', state: 'prompt_delivered', outcome: 'completed' })!;
		assert.deepStrictEqual({ outcome: run.outcome, stop: canStopCloudProjectAutomationRun(run) }, { outcome: 'completed', stop: false });
	});

	suite('revision paging', () => {
		test('a cursor the service refuses starts again from the first page', async () => {
			const mock = new CloudProjectAutomationsMock();
			const cursors: (string | undefined)[] = [];
			const original = mock.listRevisions.bind(mock);
			mock.listRevisions = async (automation, cursor) => {
				cursors.push(cursor);
				if (cursor === '2') {
					throw new CloudProjectsApiError('stale', 'invalid_request', 400, false);
				}
				const page = await original(automation, cursor);
				return cursor === undefined ? { ...page, nextCursor: '2' } : page;
			};
			const model = new CloudProjectAutomationsModel('p', () => ['981234'], mock, new TestUi());
			await model.refresh();
			const automation = (model.state as Extract<typeof model.state, { kind: 'ready' }>).automations[0];
			await model.loadRevisions(automation);
			await model.loadRevisions(automation, true);
			const state = model.getRevisions(automation);
			assert.deepStrictEqual({ cursors, kind: state?.kind, ids: state?.kind === 'ready' ? state.revisions.map(r => r.revisionId) : [] }, { cursors: [undefined, '2', undefined], kind: 'ready', ids: ['revision-1'] });
			model.dispose();
		});
	});

	suite('parity model', () => {
		test('a retried run keeps its request id and instructions; too long instructions are refused; older changes append', async () => {
			const mock = new CloudProjectAutomationsMock();
			const sent: [string, string | undefined][] = [];
			const original = mock.runNow.bind(mock);
			let failures = 1;
			mock.runNow = async (automation, requestId, prompt) => {
				sent.push([requestId, prompt]);
				if (failures-- > 0) {
					throw new CloudProjectsApiError('network', 'network', undefined, true);
				}
				return original(automation, requestId, prompt);
			};
			const ui = new TestUi();
			ui.confirmRetryAfterUnknownOutcome = async () => true;
			const model = new CloudProjectAutomationsModel('p', () => ['981234'], mock, ui);
			await model.refresh();
			const automation = (model.state as Extract<typeof model.state, { kind: 'ready' }>).automations[0];
			await model.run(automation, ' more ');
			const tooLong = await model.run(automation, 'x'.repeat(24_001));
			await model.loadRevisions(automation);
			await model.loadRevisions(automation, true);
			const revisions = model.getRevisions(automation);
			assert.deepStrictEqual({
				sent: sent.length > 1 ? [sent[0][0] === sent[1][0], sent.map(entry => entry[1])] : sent,
				tooLong: tooLong.status,
				revisions: revisions?.kind === 'ready' ? [revisions.revisions.length > 0, new Set(revisions.revisions.map(r => r.revisionId)).size === revisions.revisions.length] : undefined,
			}, { sent: [true, ['more', 'more']], tooLong: CloudProjectsWriteStatus.Failed, revisions: [true, true] });
			model.dispose();
		});
	});

	suite('model', () => {
		function createModel(provider: ICloudProjectAutomationsProvider = new CloudProjectAutomationsMock()) {
			const ui = new TestUi();
			const model = new CloudProjectAutomationsModel('p', () => ['981234'], provider, ui);
			return { model, ui, provider };
		}

		function ready(model: CloudProjectAutomationsModel) {
			const state = model.state;
			assert.strictEqual(state.kind, 'ready');
			return state as Extract<typeof state, { kind: 'ready' }>;
		}

		test('loads automations and proposals, and dismisses a proposal', async () => {
			const { model } = createModel();
			await model.refresh();
			const state = ready(model);
			assert.deepStrictEqual(state.proposals.map(p => p.proposalId), ['proposal-triage', 'proposal-weekly']);
			const result = await model.dismiss(state.proposals[0]);
			assert.strictEqual(result.status, CloudProjectsWriteStatus.Succeeded);
			assert.deepStrictEqual(ready(model).proposals.map(p => p.proposalId), ['proposal-weekly']);
			model.dispose();
		});

		test('enables, disables and runs an automation, and loads history', async () => {
			const { model } = createModel();
			await model.refresh();
			const automation = ready(model).automations[0];
			await model.setEnabled(automation, false);
			assert.strictEqual(ready(model).automations[0].enabled, false);
			assert.strictEqual((await model.run(ready(model).automations[0])).status, CloudProjectsWriteStatus.Succeeded);
			await model.loadHistory(ready(model).automations[0]);
			const history = model.getHistory(ready(model).automations[0]);
			assert.strictEqual(history?.kind, 'ready');
			model.dispose();
		});

		test('a stale generation refreshes instead of resending', async () => {
			const mock = new CloudProjectAutomationsMock();
			const { model } = createModel(mock);
			await model.refresh();
			const stale = ready(model).automations[0];
			await mock.setEnabled(stale, false);
			const result = await model.setEnabled(stale, true);
			assert.notStrictEqual(result.status, CloudProjectsWriteStatus.Succeeded);
			assert.strictEqual(ready(model).automations[0].enabled, false);
			model.dispose();
		});

		test('only active runs can be stopped', async () => {
			assert.strictEqual(canStopCloudProjectAutomationRun({ runId: 'r', automationId: 'a', revisionId: 'v', state: 'running', origin: 'cron' }), true);
			assert.strictEqual(canStopCloudProjectAutomationRun({ runId: 'r', automationId: 'a', revisionId: 'v', state: 'completed', outcome: 'completed', origin: 'cron' }), false);
			const real = createModel(createClient(() => json({})).client);
			assert.strictEqual(real.model.canAuthor, true);
			real.model.dispose();
		});
	});
	suite('authoring', () => {
		const input = { name: 'Weekly', prompt: 'Summarize', repositoryId: '7', enabled: true, triggers: [{ kind: 'schedule' as const, cron: '0 9 * * 1' }] };
		const existing = parseCloudProjectAutomation(rawAutomation)!;

		test('a create sends the project tag and enabled, an edit sends neither and a matching If-Match', async () => {
			const create = buildCloudProjectAutomationSaveBody({ commandId: 'c1', definitionId: 'd1', projectId: 'proj', input });
			assert.deepStrictEqual(Object.keys(create).sort(), ['commandId', 'definitionId', 'enabled', 'expectedGeneration', 'name', 'prompt', 'tags', 'triggers']);
			assert.deepStrictEqual({ generation: create.expectedGeneration, tags: create.tags }, { generation: 0, tags: ['project:proj'] });
			const edit = buildCloudProjectAutomationSaveBody({ commandId: 'c2', definitionId: 'a1', projectId: 'proj', input, automation: existing });
			assert.deepStrictEqual({ generation: edit.expectedGeneration, tags: Object.keys(edit).includes('tags'), enabled: Object.keys(edit).includes('enabled') }, { generation: 3, tags: false, enabled: false });

			const headers: (HeadersInit | undefined)[] = [];
			const client = new CloudProjectAutomationsClient(new CloudProjectsApiClient(async () => 'token', async (_url, init) => {
				headers.push(init?.headers);
				return json({});
			}));
			await client.authoring!.save({ commandId: 'c2', definitionId: 'a1', projectId: 'proj', input, automation: existing });
			assert.strictEqual((headers[0] as Headers).get('If-Match'), '"3"');
		});

		test('an edit sends only what changed, and the enable header is quoted too', async () => {
			const unchanged = { ...input, name: existing.name, triggers: existing.triggers };
			const body = buildCloudProjectAutomationSaveBody({ commandId: 'c', definitionId: 'a1', projectId: 'p', input: { ...unchanged, prompt: 'New', modelId: 'm' }, automation: existing, original: { prompt: 'Old', modelId: 'm' } });
			assert.deepStrictEqual(Object.keys(body).sort(), ['commandId', 'definitionId', 'expectedGeneration', 'prompt']);
			const headers: (HeadersInit | undefined)[] = [];
			const client = new CloudProjectAutomationsClient(new CloudProjectsApiClient(async () => 'token', async (_url, init) => {
				headers.push(init?.headers);
				return json({});
			}));
			await client.setEnabled(existing, false, 'c1');
			assert.strictEqual((headers[0] as Headers).get('If-Match'), '"3"');
		});

		test('unreadable triggers are kept and sent back unchanged', () => {
			const parsed = parseCloudProjectAutomation({ ...rawAutomation, triggers: [{ event: 'cron', cron: '0 9 * * 1' }, { future: 1 }, 'odd'] })!;
			assert.deepStrictEqual(parsed.triggers.map(trigger => trigger.kind), ['schedule', 'other', 'other']);
			const body = buildCloudProjectAutomationSaveBody({ commandId: 'c', definitionId: 'd', projectId: 'p', input: { ...input, triggers: parsed.triggers } });
			assert.deepStrictEqual(body.triggers, [{ event: 'cron', cron: '0 9 * * 1' }, { future: 1 }, 'odd']);
		});

		test('values sent back to the service are raw and the whole record is limited', () => {
			const catalog = parseCloudProjectTriggerCatalog({ entries: [{ event: 'issues', label: 'Issues', actions: ['opened'] }] });
			assert.deepStrictEqual([catalog[0].event, catalog[0].actions], ['issues', ['opened']]);
			const trigger = { kind: 'event' as const, event: 'issues.labeled', filters: { labels: ['x'.repeat(9000)] } };
			assert.notStrictEqual(validateCloudProjectAutomationInput({ ...input, prompt: '€'.repeat(7900), triggers: [trigger] }).record, undefined);
		});

		test('a revision conflict is handled like a generation conflict, other refusals are worded', async () => {
			for (const code of ['automation_revision_conflict', 'write_access_required']) {
				const { client } = createClient(() => json({ error: { code, message: 'x' } }, 409));
				const model = new CloudProjectAutomationsModel('p', () => ['7'], client, new TestUi());
				const result = await model.save(input, existing);
				assert.notStrictEqual(result.status, CloudProjectsWriteStatus.Succeeded);
				model.dispose();
			}
		});

		test('only plain selector terms become tags, and empty selectors fall back to the defaults', () => {
			const selection = parseCloudProjectAutomationSelection({ automations: [{ repositoryId: '7', automationId: 'a1' }], selectors: [{ tag: 'team:x' }, '!k', 'k!=v', 'k in (a,b)', 'a,b', 'env=prod', 'plain'], partial: true }, 'p1');
			assert.deepStrictEqual({ members: [...selection.members!], partial: selection.partial, tags: selection.tags }, { members: ['7/a1'], partial: true, tags: ['team:x', 'env=prod', 'plain'] });
			assert.deepStrictEqual(parseCloudProjectAutomationSelection({ automations: [], selectors: [], defaultSelectors: ['project:p1'] }, 'p1').tags, ['project:p1']);
			const expression = parseCloudProjectAutomationSelection({ automations: [], selectors: ['project:p1,x!=y'] }, 'p1');
			assert.deepStrictEqual({ tags: expression.tags, own: expression.includesProjectTag }, { tags: [], own: true });
		});

		test('a new automation is refused when the selectors give no usable tag', async () => {
			const mock = new CloudProjectAutomationsMock();
			const sent: unknown[] = [];
			const provider: ICloudProjectAutomationsProvider = Object.assign(Object.create(mock), {
				getProjectSelection: async () => parseCloudProjectAutomationSelection({ automations: [], selectors: ['!k'] }, 'p'),
				authoring: { ...mock.authoring, save: async (request: unknown) => { sent.push(request); } },
			});
			const model = new CloudProjectAutomationsModel('p', () => ['981234'], provider, new TestUi());
			await model.refresh();
			assert.notStrictEqual((await model.save(input)).status, CloudProjectsWriteStatus.Succeeded);
			assert.strictEqual(sent.length, 0);
			model.dispose();
		});

		test('an unreadable preview never hides the list silently', async () => {
			const mock = new CloudProjectAutomationsMock();
			const provider: ICloudProjectAutomationsProvider = Object.assign(Object.create(mock), { getProjectSelection: async () => parseCloudProjectAutomationSelection({}, 'p') });
			const model = new CloudProjectAutomationsModel('p', () => ['981234'], provider, new TestUi());
			await model.refresh();
			const state = model.state as { automations: readonly unknown[]; partial: boolean };
			assert.deepStrictEqual({ some: state.automations.length > 0, partial: state.partial }, { some: true, partial: true });
			model.dispose();
		});

		test('an edited cron is written back to the field it was read from', () => {
			assert.deepStrictEqual(withCloudProjectScheduleCron({ event: 'cron', expression: '0 9 * * 1', x: 1 }, '5 4 * * *'), { event: 'cron', expression: '5 4 * * *', x: 1 });
			assert.deepStrictEqual(withCloudProjectScheduleCron({ schedule: { cron: '0 9 * * 1', tz: 'u' } }, '5 4 * * *'), { schedule: { cron: '5 4 * * *', tz: 'u' } });
			assert.deepStrictEqual(withCloudProjectScheduleCron({ event: 'cron', cron: '0 9 * * 1', x: 1 }, '5 4 * * *'), { event: 'cron', cron: '5 4 * * *', x: 1 });
		});

		test('after a conflict only what the person edited is sent, measured against the opened form', () => {
			const opened = { name: 'Weekly', triggers: existing.triggers, prompt: 'Old' };
			const refreshed = { ...existing, name: 'Renamed elsewhere', triggers: [{ kind: 'schedule' as const, cron: '1 1 * * *' }], generation: 9 };
			const body = buildCloudProjectAutomationSaveBody({ commandId: 'c', definitionId: 'a1', projectId: 'p', input: { ...input, name: 'Weekly', prompt: 'Mine', triggers: existing.triggers }, automation: refreshed, original: opened });
			assert.deepStrictEqual(body, { commandId: 'c', definitionId: 'a1', expectedGeneration: 9, prompt: 'Mine' });
		});

		test('limits are counted in bytes', () => {
			const multibyte = (count: number) => '€'.repeat(count);
			const errors = validateCloudProjectAutomationInput({ ...input, name: multibyte(86), prompt: multibyte(8001) });
			assert.deepStrictEqual({ name: errors.name !== undefined, prompt: errors.prompt !== undefined }, { name: true, prompt: true });
			const ok = validateCloudProjectAutomationInput({ ...input, name: multibyte(85), prompt: multibyte(8000) });
			assert.strictEqual(ok.hasErrors, false);
			assert.notStrictEqual(validateCloudProjectAutomationInput({ ...input, triggers: Array.from({ length: 101 }, () => input.triggers[0]) }).triggers, undefined);
		});

		test('the same form repeats its command and a changed form makes a new one', async () => {
			const ids: string[] = [];
			const mock = new CloudProjectAutomationsMock();
			const authoring = mock.authoring!;
			const failing: ICloudProjectAutomationsProvider = Object.assign(Object.create(mock), {
				authoring: {
					...authoring,
					save: async (request: { commandId: string; definitionId: string }) => {
						ids.push(`${request.commandId}/${request.definitionId}`);
						throw new Error('down');
					},
				},
			});
			const model = new CloudProjectAutomationsModel('p', () => ['981234'], failing, new TestUi());
			await model.save(input);
			await model.save(input);
			await model.save({ ...input, name: 'Other' });
			assert.deepStrictEqual({ same: ids[0] === ids[1], changed: ids[2] !== ids[1] }, { same: true, changed: true });
			model.dispose();
		});

		test('a stale edit conflicts, keeps the list current and is not resent', async () => {
			const mock = new CloudProjectAutomationsMock();
			const ui = new TestUi();
			const model = new CloudProjectAutomationsModel('p', () => ['981234'], mock, ui);
			await model.refresh();
			const stale = (model.state as { automations: readonly typeof existing[] }).automations[0];
			await mock.setEnabled(stale, false);
			const result = await model.save({ ...input, name: 'Edited' }, stale);
			assert.notStrictEqual(result.status, CloudProjectsWriteStatus.Succeeded);
			const fresh = (model.state as { automations: readonly typeof existing[] }).automations[0];
			assert.notStrictEqual(fresh.name, 'Edited');
			assert.strictEqual((await model.save({ ...input, name: 'Edited' }, fresh)).status, CloudProjectsWriteStatus.Succeeded);
			model.dispose();
		});

		test('delete: runs still stopping repeats the same delete, an unavailable service does not', async () => {
			const attempts: string[] = [];
			const stopping = createClient(request => {
				attempts.push(`${request.method} ${request.url}`);
				return attempts.length === 1 ? json({ error: { code: 'automation_runs_stop_incomplete', message: 'stopping' } }, 409) : new Response(null, { status: 204 });
			});
			const ui = new TestUi();
			ui.confirmRetryAfterUnknownOutcome = async () => true;
			const model = new CloudProjectAutomationsModel('p', () => ['7'], stopping.client, ui);
			assert.strictEqual((await model.delete(existing)).status, CloudProjectsWriteStatus.Succeeded);
			assert.deepStrictEqual(attempts.slice(0, 2), ['DELETE repositories/7/automations/a1', 'DELETE repositories/7/automations/a1']);
			model.dispose();

			const unavailable = createClient(() => json({ error: { code: 'automation_delete_unavailable', message: 'unavailable' } }, 503));
			const outcome = await unavailable.client.authoring!.delete(existing).then(() => undefined, error => error);
			assert.deepStrictEqual({ code: outcome.code, unknown: outcome.outcomeUnknown }, { code: 'automation_delete_unavailable', unknown: false });
			assert.strictEqual(unavailable.requests.length, 1);
		});

		test('triggers use the event field, existing ones round-trip and event triggers keep their filters', () => {
			const parsed = parseCloudProjectAutomation({ ...rawAutomation, triggers: [{ event: 'cron', cron: '0 9 * * 1', future: 1 }, { event: 'pull_request.closed', merged: true }] })!;
			assert.deepStrictEqual(parsed.triggers.map(trigger => trigger.kind), ['schedule', 'event']);
			const body = buildCloudProjectAutomationSaveBody({ commandId: 'c', definitionId: 'd', projectId: 'p', input: { ...input, triggers: [...parsed.triggers, { kind: 'schedule', cron: '5 4 * * *' }, { kind: 'event', event: 'workflow_run.completed', filters: { conclusions: ['failure'] } }] } });
			assert.deepStrictEqual(body.triggers, [
				{ event: 'cron', cron: '0 9 * * 1', future: 1 },
				{ event: 'pull_request.closed', merged: true },
				{ event: 'cron', cron: '5 4 * * *' },
				{ event: 'workflow_run.completed', conclusions: ['failure'] },
			]);
		});

		test('the earliest of the listed times is the next run', () => {
			assert.strictEqual(parseTriggerValidation({ next: ['2027-01-11T09:00:00Z', '2027-01-04T09:00:00Z', '2027-01-18T09:00:00Z'] }).next, '2027-01-04T09:00:00Z');
			assert.strictEqual(parseTriggerValidation({ next: null }).next, undefined);
		});

		test('models need an enabled policy, and clearing the model clears the effort', () => {
			const models = parseCloudProjectAutomationModels({ models: [{ id: 'a', name: 'A', policyState: '', reasoningEfforts: ['low'] }, { id: 'b', policyState: 'enabled', reasoningEfforts: null }, { id: 'c', policyState: 'disabled' }] });
			assert.deepStrictEqual(models.map(model => [model.id, model.reasoningEfforts]), [['a', ['low']], ['b', []]]);
			const body = (modelId?: string, reasoningEffort?: string) => buildCloudProjectAutomationSaveBody({ commandId: 'c', definitionId: 'a1', projectId: 'p', input: { ...input, modelId, reasoningEffort }, automation: existing });
			assert.deepStrictEqual([body().modelId, Object.keys(body()).includes('reasoningEffort')], [undefined, false]);
			assert.deepStrictEqual({ modelId: body('', 'low').modelId, effort: body('', 'low').reasoningEffort }, { modelId: '', effort: '' });
			assert.strictEqual(body('a', 'low').reasoningEffort, 'low');
		});

		test('the trigger catalog hides unsupported events and actions', () => {
			const catalog = parseCloudProjectTriggerCatalog({
				entries: [
					{ event: 'issues', label: 'Issues', actions: ['opened', 'edited'], unsupportedActions: [{ action: 'edited', supported: false }] },
					{ event: 'deployment', label: 'Deployment', supported: false, actions: ['created'] },
				]
			});
			assert.deepStrictEqual(catalog, [{ event: 'issues', label: 'Issues', actions: ['opened'], conclusions: new Map() }]);
		});

		test('refusals of a save are worded clearly', async () => {
			const refusal = (code: string) => createClient(() => json({ error: { code, message: 'x' } }, 409)).client;
			const messages: string[] = [];
			const ui = new TestUi();
			ui.showError = message => messages.push(message);
			for (const code of ['automation_name_conflict', 'automation_project_required', 'automation_deleted']) {
				const model = new CloudProjectAutomationsModel('p', () => ['7'], refusal(code), ui);
				assert.strictEqual((await model.save(input)).status, CloudProjectsWriteStatus.Failed);
				model.dispose();
			}
			assert.strictEqual(new Set(messages).size, 3);
			assert.strictEqual(messages.some(message => message.endsWith(': x')), false);
		});

		test('trigger validation is parsed', async () => {
			const { client, requests } = createClient(() => json({ triggers: [], next: ['2025-01-20T09:00:00Z'], warnings: ['soon'] }));
			const result = await client.authoring!.validateTriggers!('7', input.triggers);
			assert.deepStrictEqual({ next: result.next, warnings: result.warnings, url: requests[0].url }, { next: '2025-01-20T09:00:00Z', warnings: ['soon'], url: 'repositories/7/automation-trigger-validation' });
		});
	});

	suite('credentials', () => {
		const automation = parseCloudProjectAutomation(rawAutomation)!;
		const secret = 'sk-very-secret-value';

		test('validates names, audiences, secret size in bytes and the limit', () => {
			const ok = (name: string, input: Parameters<typeof validateCloudProjectCredential>[1], existing: string[] = []) => validateCloudProjectCredential(name, input, existing) === undefined;
			const eight = ['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h'];
			assert.deepStrictEqual({
				good: ok('deploy_token-1', { kind: 'secret', value: 'x' }),
				upper: ok('Deploy', { kind: 'secret', value: 'x' }),
				digitFirst: ok('1a', { kind: 'secret', value: 'x' }),
				longName: ok('a'.repeat(65), { kind: 'secret', value: 'x' }),
				audience: ok('a', { kind: 'oidc', audience: 'https://example.com' }),
				audienceSpace: ok('a', { kind: 'oidc', audience: 'has space' }),
				audienceLong: ok('a', { kind: 'oidc', audience: 'x'.repeat(257) }),
				secretBytes: ok('a', { kind: 'secret', value: 'é'.repeat(8192) }),
				secretLimit: ok('a', { kind: 'secret', value: 'é'.repeat(8193) }),
				ninth: ok('z', { kind: 'secret', value: 'x' }, eight),
				replace: ok('a', { kind: 'secret', value: 'x' }, eight),
				leaks: String(validateCloudProjectCredential('a', { kind: 'secret', value: 'é'.repeat(9000) }, [])).includes('éé'),
			}, { good: true, upper: false, digitFirst: false, longName: false, audience: true, audienceSpace: false, audienceLong: false, secretBytes: true, secretLimit: false, ninth: false, replace: true, leaks: false });
		});

		test('parses the list and the subject', () => {
			const parsed = parseCloudProjectAutomationCredentials({ items: [{ name: 'a', kind: 'oidc', audience: 'aud', configured: true, available: true }, 'bad'], oidc: { subject: 'sub' } });
			assert.deepStrictEqual({ names: parsed.items.map(item => item.name), subject: parsed.oidcSubject, malformed: parseCloudProjectAutomationCredentials('nope') }, { names: ['a'], subject: 'sub', malformed: { items: [], oidcSubject: undefined } });
		});

		test('the client writes with PUT and DELETE and never retries a secret', async () => {
			const calls = createClient(request => request.method === 'GET' ? json({ items: [], oidc: {} }) : json({}));
			await calls.client.credentials!.save(automation, 'tok', { kind: 'secret', value: secret }, 'c1');
			await calls.client.credentials!.remove(automation, 'tok', 'c2');
			const failing = createClient(() => json({}, 503));
			await assert.rejects(failing.client.credentials!.save(automation, 'tok', { kind: 'secret', value: secret }, 'c3'));
			let noAnswer = 0;
			const silent = new CloudProjectAutomationsClient(new CloudProjectsApiClient(async () => 'token', async () => { noAnswer++; throw new TypeError('network'); }));
			await assert.rejects(silent.credentials!.save(automation, 'tok', { kind: 'secret', value: secret }, 'c4'));
			assert.deepStrictEqual({
				requests: calls.requests.map(request => `${request.method} ${request.url.replace(/^repositories\/[^/]+\/automations\/[^/]+/, '')}`),
				bodies: calls.requests.map(request => request.body),
				attempts: failing.requests.length,
				noAnswer,
			}, {
				requests: ['PUT /credentials/tok', 'DELETE /credentials/tok'],
				bodies: [{ commandId: 'c1', kind: 'secret', value: secret }, { commandId: 'c2' }],
				attempts: 1,
				noAnswer: 1,
			});
		});

		test('an unknown outcome is not resent, is not confirmed and does not echo the secret', async () => {
			const mock = new CloudProjectAutomationsMock();
			let saves = 0;
			let lists = 0;
			const credentials = {
				list: async () => { lists++; return { items: [] }; },
				save: async () => { saves++; throw new CloudProjectsApiError(`failed with ${secret}`, 'http_503', 503, true); },
				remove: async () => { },
			};
			const ui = new TestUi();
			let confirms = 0;
			ui.confirmRetryAfterUnknownOutcome = async () => { confirms++; return true; };
			const model = new CloudProjectAutomationsModel('p', () => ['981234'], Object.assign(Object.create(mock), { credentials }) as ICloudProjectAutomationsProvider, ui);
			const result = await model.saveCredential(automation, 'tok', { kind: 'secret', value: secret });
			assert.deepStrictEqual({ result, saves, lists, confirms, leaked: ui.errors.some(message => message.includes(secret)), errors: ui.errors.length }, { result: CloudProjectCredentialWriteStatus.Unconfirmed, saves: 1, lists: 1, confirms: 0, leaked: false, errors: 1 });
			model.dispose();
		});

		test('a forbidden or missing list is unavailable, not empty', async () => {
			for (const code of [403, 404]) {
				const mock = new CloudProjectAutomationsMock();
				const credentials = { list: async () => { throw new CloudProjectsApiError('x', code === 403 ? 'not_authorized' : 'gateway_miss', code, false); }, save: async () => { }, remove: async () => { } };
				const model = new CloudProjectAutomationsModel('p', () => ['981234'], Object.assign(Object.create(mock), { credentials }) as ICloudProjectAutomationsProvider, new TestUi());
				await model.loadCredentials(automation);
				assert.strictEqual(model.getCredentials(automation)?.kind, 'unavailable');
				model.dispose();
			}
		});
	});

	suite('run outputs and menu focus', () => {
		test('outputs are read only for an expanded run, from the run path, and untrusted values are bounded', async () => {
			const { client, requests } = createClient(() => json({ items: [{ kind: 'pull_request', title: 'A', url: 'https://github.com/o/r/pull/1' }, { title: 'B', url: 'javascript:alert(1)' }, {}] }));
			const automation = parseCloudProjectAutomation(rawAutomation)!;
			const run = parseCloudProjectAutomationRun({ id: 'run/1', state: 'completed' })!;
			const before = requests.length;
			const result = await client.getRunOutputs(automation, run);
			assert.deepStrictEqual({ before, requests: requests.map(r => `${r.method} ${r.url}`), result }, {
				before: 0,
				requests: ['GET repositories/7/automation-runs/run%2F1/outputs'],
				result: { outputs: [{ kind: 'pull_request', title: 'A', url: 'https://github.com/o/r/pull/1', text: undefined }, { kind: undefined, title: 'B', url: undefined, text: undefined }], truncated: false },
			});
		});

		test('a body without items is a failure, not an empty list', async () => {
			assert.strictEqual(parseCloudProjectAutomationRunOutputs({}), undefined);
			const { client } = createClient(() => json({}));
			await assert.rejects(client.getRunOutputs(parseCloudProjectAutomation(rawAutomation)!, parseCloudProjectAutomationRun({ id: 'r', state: 'completed' })!));
		});

		test('the model loads outputs of one run on request and reports a failure with a way to retry', async () => {
			const mock = new CloudProjectAutomationsMock();
			let fail = true;
			const original = mock.getRunOutputs.bind(mock);
			mock.getRunOutputs = async (automation, run) => {
				if (fail) {
					throw new CloudProjectsApiError('Broken', 'server_error', 500, false);
				}
				return original(automation, run);
			};
			const model = new CloudProjectAutomationsModel('p', () => ['981234'], mock, new TestUi());
			await model.refresh();
			const automation = (model.state as Extract<typeof model.state, { kind: 'ready' }>).automations[0];
			const run = (await mock.listRuns('981234', automation.automationId)).runs[0];
			const untouched = model.getRunOutputs(run);
			await model.loadRunOutputs(automation, run);
			const failed = model.getRunOutputs(run)?.kind;
			fail = false;
			await model.loadRunOutputs(automation, run);
			const ready = model.getRunOutputs(run);
			assert.deepStrictEqual({ untouched, failed, ready: ready?.kind === 'ready' ? ready.outputs.map(o => o.title) : ready }, { untouched: undefined, failed: 'error', ready: ['Update dependencies'] });
			model.dispose();
		});

		test('a paged or partial answer is not complete, and a short one is', () => {
			const items = [{ title: 'A' }];
			assert.deepStrictEqual([{ items, nextCursor: 'c' }, { items, partial: true }, { items, complete: false }, { items, complete: true }, { items }].map(body => parseCloudProjectAutomationRunOutputs(body)?.truncated), [true, true, true, false, false]);
		});

		test('an output without a title is labelled by its kind or as an output', () => {
			assert.deepStrictEqual([{ kind: 'pull_request', title: '' }, { kind: 'whatever', title: ' ' }, { title: '' }, { title: 'Named', kind: 'issue' }].map(getCloudProjectRunOutputLabel), ['Pull Request', 'Output', 'Output', 'Named']);
			assert.deepStrictEqual(parseCloudProjectAutomationRunOutputs({ items: [{ text: 'only text' }] })?.outputs.map(o => [o.title, o.text]), [['', 'only text']]);
		});

		test('an older load of the outputs never replaces a newer one', async () => {
			const mock = new CloudProjectAutomationsMock();
			const releases: (() => void)[] = [];
			mock.getRunOutputs = (_automation, _run) => {
				const index = releases.length + 1;
				return new Promise(resolve => releases.push(() => resolve({ outputs: [{ title: `answer ${index}` }], truncated: false })));
			};
			const model = new CloudProjectAutomationsModel('p', () => ['981234'], mock, new TestUi());
			await model.refresh();
			const automation = (model.state as Extract<typeof model.state, { kind: 'ready' }>).automations[0];
			const run = (await mock.listRuns('981234', automation.automationId)).runs[0];
			const first = model.loadRunOutputs(automation, run);
			const second = model.loadRunOutputs(automation, run);
			releases[1]();
			await second;
			releases[0]();
			await first;
			const state = model.getRunOutputs(run);
			assert.deepStrictEqual(state?.kind === 'ready' ? state.outputs.map(o => o.title) : state, ['answer 2']);
			model.dispose();
		});

		test('focus returns to the menu button unless an action ran and the focus is elsewhere', () => {
			assert.deepStrictEqual([shouldRestoreFocusAfterMenu(false, false), shouldRestoreFocusAfterMenu(true, false), shouldRestoreFocusAfterMenu(true, true), shouldRestoreFocusAfterMenu(false, true)], [true, false, true, true]);
		});
	});
});
