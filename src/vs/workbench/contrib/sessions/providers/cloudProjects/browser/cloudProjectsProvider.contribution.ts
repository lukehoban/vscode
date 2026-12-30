/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Disposable, DisposableStore, MutableDisposable } from '../../../../../../base/common/lifecycle.js';
import { registerWorkbenchContribution2, WorkbenchPhase } from '../../../../../common/contributions.js';
import { ISessionsProvidersService } from '../../../browser/sessionsProvidersService.js';
import { ICloudProjectsService } from './cloudProjectsService.js';
import { CloudProjectsSessionsProvider } from './cloudProjectsSessionsProvider.js';

/** Registers the Cloud Projects sessions provider while Cloud Projects is turned on; while off, nothing is registered. */
export class CloudProjectsProviderContribution extends Disposable {

	static readonly ID = 'workbench.contrib.sessions.cloudProjectsProvider';

	private readonly _registration = this._register(new MutableDisposable());

	constructor(
		@ICloudProjectsService private readonly cloudProjectsService: ICloudProjectsService,
		@ISessionsProvidersService private readonly sessionsProvidersService: ISessionsProvidersService,
	) {
		super();
		this._update();
		this._register(this.cloudProjectsService.onDidChangeEnabled(() => this._update()));
	}

	private _update(): void {
		if (!this.cloudProjectsService.enabled) {
			this._registration.clear();
		} else if (!this._registration.value) {
			const store = new DisposableStore();
			this._registration.value = store;
			const provider = store.add(new CloudProjectsSessionsProvider(this.cloudProjectsService.model));
			store.add(this.sessionsProvidersService.registerProvider(provider));
		}
	}
}

registerWorkbenchContribution2(CloudProjectsProviderContribution.ID, CloudProjectsProviderContribution, WorkbenchPhase.AfterRestored);
