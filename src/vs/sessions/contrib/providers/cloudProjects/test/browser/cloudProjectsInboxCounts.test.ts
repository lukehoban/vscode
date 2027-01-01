/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { DeferredPromise } from '../../../../../../base/common/async.js';
import { Event } from '../../../../../../base/common/event.js';
import { mock, upcastPartial } from '../../../../../../base/test/common/mock.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../base/test/common/utils.js';
import { TestConfigurationService } from '../../../../../../platform/configuration/test/common/testConfigurationService.js';
import { CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING } from '../../../../../../workbench/contrib/sessions/common/cloudProjectsConstants.js';
import { ICloudProjectsService } from '../../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { CloudProjectsInboxCountsService } from '../../browser/cloudProjectsInboxCounts.js';

suite('Cloud Projects inbox counts', () => {
	const store = ensureNoDisposablesAreLeakedInTestSuite();

	type Summary = Awaited<ReturnType<ICloudProjectsService['data']['getInboxSummary']>>;

	function create(getInboxSummary: () => Promise<Summary>, flat = true) {
		return store.add(new CloudProjectsInboxCountsService(
			new class extends mock<ICloudProjectsService>() {
				override readonly enabled = true;
				override readonly onDidChangeEnabled = Event.None;
				override readonly model = upcastPartial<ICloudProjectsService['model']>({ onDidChange: Event.None });
				override readonly data = upcastPartial<ICloudProjectsService['data']>({ getInboxSummary });
			},
			new TestConfigurationService({ [CLOUD_PROJECTS_FLAT_NAVIGATION_SETTING]: flat }),
		));
	}

	test('the row and the tab share one request, and what the Inbox reports meanwhile wins', async () => {
		let requests = 0;
		const answer = new DeferredPromise<Summary>();
		const service = create(() => { requests++; return answer.p; });
		const reads = [service.refresh(), service.refresh()];
		service.report('a', 1);
		answer.complete({ projects: [['a', 2], ['b', 4]].map(([projectId, open]) => upcastPartial<Summary['projects'][number]>({ projectId: String(projectId), open: Number(open) })) });
		await Promise.all(reads);
		await service.refresh();
		assert.deepStrictEqual({ requests, counts: [...service.counts.get()] }, { requests: 1, counts: [['a', 1], ['b', 4]] });
	});

	test('nothing is read without flat navigation, and a failed read shows no count', async () => {
		let requests = 0;
		const fail = async () => { requests++; throw new Error('offline'); };
		await create(fail, false).refresh();
		const requestsWhenOff = requests;
		const service = create(fail);
		service.report('a', 1);
		await service.refresh();
		assert.deepStrictEqual({ requestsWhenOff, requests, counts: [...service.counts.get()] }, { requestsWhenOff: 0, requests: 1, counts: [] });
	});
});
