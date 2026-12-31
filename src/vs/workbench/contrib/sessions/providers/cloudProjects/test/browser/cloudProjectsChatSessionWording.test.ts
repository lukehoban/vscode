/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { URI } from '../../../../../../../base/common/uri.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { NullLogService } from '../../../../../../../platform/log/common/log.js';
import { CloudProjectsMockChatBackend } from '../../common/cloudProjectsChatMock.js';
import { ICloudProjectChatSnapshot } from '../../common/cloudProjectsChat.js';
import { CloudProjectsOutbox } from '../../common/cloudProjectsOutbox.js';
import { CloudProjectsCoordinatorChatSession, describeFailure } from '../../browser/cloudProjectsChatSession.js';

class NotStartedBackend extends CloudProjectsMockChatBackend {
	constructor(private readonly _parentSessionId: string | undefined, private readonly _hasSnapshot = true) {
		super();
	}

	override async getSnapshot(): Promise<ICloudProjectChatSnapshot | undefined> {
		if (!this._hasSnapshot) {
			return undefined;
		}
		return { session: { sessionId: 'session-a', status: 'not_started', messages: [], parentSessionId: this._parentSessionId }, history: {} };
	}
}

suite('Cloud Projects chat wording', () => {

	const store = ensureNoDisposablesAreLeakedInTestSuite();

	async function notStartedMessage(parentSessionId: string | undefined, isWorker?: () => boolean, hasSnapshot = true): Promise<string | undefined> {
		const backend = new NotStartedBackend(parentSessionId, hasSnapshot);
		const outbox = store.add(new CloudProjectsOutbox(backend, { load: () => [], save: () => { } }));
		const session = store.add(new CloudProjectsCoordinatorChatSession({
			sessionResource: URI.parse('cloud-projects:/session-a'),
			sessionId: 'session-a',
			participant: 'test',
			backend,
			outbox,
			isWorker,
			pickRecovery: async () => undefined,
			logService: new NullLogService(),
		}));
		await session.load();
		return session.historyStatus.get()?.message;
	}

	test('a worker that has not started is not called a coordinator', async () => {
		assert.deepStrictEqual({
			coordinator: await notStartedMessage(undefined),
			workerByParent: await notStartedMessage('coordinator-a'),
			coordinatorIgnoresOwnerFallback: await notStartedMessage(undefined, () => true),
			workerByOwnerWithoutSnapshot: await notStartedMessage(undefined, () => true, false),
		}, {
			coordinator: `The coordinator hasn't started yet. Sending a message starts it.`,
			workerByParent: `This worker hasn't started yet. Sending a message starts it.`,
			coordinatorIgnoresOwnerFallback: `The coordinator hasn't started yet. Sending a message starts it.`,
			workerByOwnerWithoutSnapshot: `This worker hasn't started yet. Sending a message starts it.`,
		});
	});

	test('send failures name the worker or the coordinator', () => {
		const kinds = [{ kind: 'turnActive' }, { kind: 'sessionNotReady' }, { kind: 'sessionStopped' }] as const;
		assert.deepStrictEqual({
			coordinator: kinds.map(failure => describeFailure(failure)),
			worker: kinds.map(failure => describeFailure(failure, true)),
		}, {
			coordinator: [
				'The coordinator is busy with a turn. Try again in a moment.',
				`The coordinator isn't ready yet, so your message has not been sent. It is sent again automatically for a few minutes; after that you can retry or edit it.`,
				'The coordinator has stopped. It needs a new worker before it can continue.',
			],
			worker: [
				'This worker is busy with a turn. Try again in a moment.',
				`This worker isn't ready yet, so your message has not been sent. It is sent again automatically for a few minutes; after that you can retry or edit it.`,
				`This worker has stopped, so it can't continue.`,
			],
		});
	});
});
