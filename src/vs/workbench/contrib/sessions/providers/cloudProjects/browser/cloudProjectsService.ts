/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Emitter, Event } from '../../../../../../base/common/event.js';
import { Disposable, IDisposable, toDisposable } from '../../../../../../base/common/lifecycle.js';
import { ThemeIcon } from '../../../../../../base/common/themables.js';
import { ILogService } from '../../../../../../platform/log/common/log.js';
import { IConfigurationService } from '../../../../../../platform/configuration/common/configuration.js';
import { IDefaultAccountService } from '../../../../../../platform/defaultAccount/common/defaultAccount.js';
import { InstantiationType, registerSingleton } from '../../../../../../platform/instantiation/common/extensions.js';
import { createDecorator, IInstantiationService } from '../../../../../../platform/instantiation/common/instantiation.js';
import { IAuthenticationService } from '../../../../../services/authentication/common/authentication.js';
import { CLOUD_PROJECTS_ENABLED_SETTING, CLOUD_PROJECTS_USE_MOCK_SETTING } from '../../../common/cloudProjectsConstants.js';
import { CloudProjectsMockProvider, cloudProjectsAppearanceSamples, ICloudProject } from '../common/cloudProjects.js';
import { CloudProjectsApiClient, createCloudProjectsAccessTokenProvider } from '../common/cloudProjectsApi.js';
import { CloudProjectAutomationsClient, ICloudProjectAutomationsProvider } from '../common/cloudProjectsAutomationsClient.js';
import { CloudProjectAutomationsMock } from '../common/cloudProjectsAutomationsMock.js';
import { CloudProjectOverviewClient, ICloudProjectOverviewProvider } from '../common/cloudProjectsOverviewClient.js';
import { CloudProjectOverviewMock, CloudProjectPullRequestMockReader } from '../common/cloudProjectsOverviewMock.js';
import { CloudProjectsDataClient, ICloudProjectsDataProvider } from '../common/cloudProjectsDataClient.js';
import { CloudProjectsMockDataClient } from '../common/cloudProjectsMockDataClient.js';
import { CloudProjectsManagementClient, CloudProjectsMockManagement, ICloudProjectsManagement } from '../common/cloudProjectsManagement.js';
import { CloudProjectsModel } from '../common/cloudProjectsModel.js';
import { ICloudProjectPullRequestReader } from '../common/cloudProjectsPullRequestStates.js';
import { ICloudProjectsRequestService } from '../common/cloudProjectsRequestService.js';
import { CloudProjectPullRequestGitHubReader } from './cloudProjectsPullRequestReader.js';

/**
 * An entry shown under every project in the project tree. Project views such as the Overview, Library,
 * Automations and Settings contribute their entry through {@link ICloudProjectsService.registerSection}.
 */
export interface ICloudProjectSection {
	readonly id: string;
	readonly label: string;
	readonly icon: ThemeIcon;
	/** Entries are listed in ascending order. */
	readonly order: number;
	/** Opens the view of the section for a project. Opening must only read, never resume a sandbox. */
	open(project: ICloudProject): void;
}

export interface ICloudProjectSessionOpenRequest {
	readonly project: ICloudProject;
	readonly sessionId: string;
	/** Whether the session is the conversation of a project shared with the user, in which case `sessionId` is the project. */
	readonly shared?: boolean;
	/** The worker's own name, used as the tab title when it is known. */
	readonly title?: string;
}

export const ICloudProjectsService = createDecorator<ICloudProjectsService>('cloudProjectsService');

export interface ICloudProjectsService {
	readonly _serviceBrand: undefined;

	/** Whether Cloud Projects is turned on. While off, the service makes no requests. */
	readonly enabled: boolean;
	readonly onDidChangeEnabled: Event<void>;

	readonly model: CloudProjectsModel;
	/** The operations on projects, reading from the service or the local sample data. */
	readonly management: ICloudProjectsManagement;
	/** The workers, inbox, library, automations, settings and account data, reading from the service or the local sample data. */
	readonly data: ICloudProjectsDataProvider;
	/** The automations of projects, reading from the service or the local sample data. */
	readonly automations: ICloudProjectAutomationsProvider;
	/** The Overview and Library reads of projects, from the service or the local sample data. */
	readonly overview: ICloudProjectOverviewProvider;
	/** Reads the pull requests outputs name, from GitHub or the local sample data. */
	readonly pullRequests: ICloudProjectPullRequestReader;

	readonly sections: readonly ICloudProjectSection[];
	readonly onDidChangeSections: Event<void>;
	registerSection(section: ICloudProjectSection): IDisposable;

	/** Asks the Cloud Projects chat to show a session. The tree only lists sessions; presenting them is the chat's concern. */
	readonly onDidRequestOpenSession: Event<ICloudProjectSessionOpenRequest>;
	requestOpenSession(request: ICloudProjectSessionOpenRequest): void;

	/**
	 * Whether showing a conversation could send something, because it holds messages that were not delivered yet.
	 * Views must not show such a conversation on their own. While nobody can tell, the answer is yes.
	 */
	mayOpeningSend(sessionId: string): boolean;
	/** Like {@link mayOpeningSend}, but `undefined` while nobody can tell. */
	wouldOpeningSend(sessionId: string): boolean | undefined;
	/** Fires when the answers of {@link mayOpeningSend} and {@link wouldOpeningSend} may have changed. */
	readonly onDidChangeSendCheck: Event<void>;
	/** The chat owns the undelivered messages, so it answers {@link mayOpeningSend}. */
	registerSendCheck(check: (sessionId: string) => boolean, onDidChange: Event<unknown>): IDisposable;
}

class CloudProjectsService extends Disposable implements ICloudProjectsService {

	declare readonly _serviceBrand: undefined;

	private readonly _onDidChangeEnabled = this._register(new Emitter<void>());
	readonly onDidChangeEnabled = this._onDidChangeEnabled.event;

	private readonly _onDidChangeSections = this._register(new Emitter<void>());
	readonly onDidChangeSections = this._onDidChangeSections.event;

	private readonly _onDidRequestOpenSession = this._register(new Emitter<ICloudProjectSessionOpenRequest>());
	readonly onDidRequestOpenSession = this._onDidRequestOpenSession.event;

	private readonly _onDidChangeSendCheck = this._register(new Emitter<void>());
	readonly onDidChangeSendCheck = this._onDidChangeSendCheck.event;

	readonly model: CloudProjectsModel;

	private _sections: readonly ICloudProjectSection[] = [];
	private _sendCheck: ((sessionId: string) => boolean) | undefined;
	private _enabled: boolean;
	private _useMock: boolean;
	private _client: ICloudProjectsManagement | undefined;
	private _mock: ICloudProjectsManagement | undefined;
	private _dataClient: ICloudProjectsDataProvider | undefined;
	private _mockData: ICloudProjectsDataProvider | undefined;
	private _automationsClient: ICloudProjectAutomationsProvider | undefined;
	private _mockAutomations: ICloudProjectAutomationsProvider | undefined;
	private _overviewClient: ICloudProjectOverviewProvider | undefined;
	private _mockOverview: ICloudProjectOverviewProvider | undefined;
	private _pullRequestReader: ICloudProjectPullRequestReader | undefined;
	private _mockPullRequests: ICloudProjectPullRequestReader | undefined;

	constructor(
		@IConfigurationService private readonly configurationService: IConfigurationService,
		@IAuthenticationService private readonly authenticationService: IAuthenticationService,
		@IDefaultAccountService private readonly defaultAccountService: IDefaultAccountService,
		@ICloudProjectsRequestService private readonly requestService: ICloudProjectsRequestService,
		@ILogService private readonly logService: ILogService,
		@IInstantiationService private readonly instantiationService: IInstantiationService,
	) {
		super();
		this._enabled = this.configurationService.getValue<boolean>(CLOUD_PROJECTS_ENABLED_SETTING) === true;
		this._useMock = this.configurationService.getValue<boolean>(CLOUD_PROJECTS_USE_MOCK_SETTING) === true;
		this.model = this._register(new CloudProjectsModel(() => this.management));

		this._register(this.configurationService.onDidChangeConfiguration(e => {
			if (e.affectsConfiguration(CLOUD_PROJECTS_USE_MOCK_SETTING)) {
				this._useMock = this.configurationService.getValue<boolean>(CLOUD_PROJECTS_USE_MOCK_SETTING) === true;
				if (this._enabled) {
					void this.model.refresh({ showLoading: true });
				}
			}
			if (e.affectsConfiguration(CLOUD_PROJECTS_ENABLED_SETTING)) {
				const enabled = this.configurationService.getValue<boolean>(CLOUD_PROJECTS_ENABLED_SETTING) === true;
				if (enabled !== this._enabled) {
					this._enabled = enabled;
					this._onDidChangeEnabled.fire();
				}
			}
		}));
	}

	get enabled(): boolean {
		return this._enabled;
	}

	get sections(): readonly ICloudProjectSection[] {
		return this._sections;
	}

	get management(): ICloudProjectsManagement {
		if (this._useMock) {
			return this._mock ??= new CloudProjectsMockManagement(new CloudProjectsMockProvider(cloudProjectsAppearanceSamples));
		}
		if (!this._client) {
			const api = this._createApiClient();
			this._client = new CloudProjectsManagementClient(api, new CloudProjectsDataClient(api));
		}
		return this._client;
	}

	get data(): ICloudProjectsDataProvider {
		if (this._useMock) {
			return this._mockData ??= new CloudProjectsMockDataClient();
		}
		return this._dataClient ??= new CloudProjectsDataClient(this._createApiClient());
	}

	get automations(): ICloudProjectAutomationsProvider {
		if (this._useMock) {
			return this._mockAutomations ??= new CloudProjectAutomationsMock();
		}
		return this._automationsClient ??= new CloudProjectAutomationsClient(this._createApiClient());
	}

	get overview(): ICloudProjectOverviewProvider {
		if (this._useMock) {
			return this._mockOverview ??= new CloudProjectOverviewMock();
		}
		return this._overviewClient ??= new CloudProjectOverviewClient(this._createApiClient());
	}

	get pullRequests(): ICloudProjectPullRequestReader {
		if (this._useMock) {
			return this._mockPullRequests ??= new CloudProjectPullRequestMockReader();
		}
		return this._pullRequestReader ??= this._register(this.instantiationService.createInstance(CloudProjectPullRequestGitHubReader));
	}

	private _createApiClient(): CloudProjectsApiClient {
		return new CloudProjectsApiClient(createCloudProjectsAccessTokenProvider(this.authenticationService, this.defaultAccountService), this.requestService.fetch, undefined, this.logService);
	}

	registerSection(section: ICloudProjectSection): IDisposable {
		this._sections = [...this._sections, section].sort((a, b) => a.order - b.order);
		this._onDidChangeSections.fire();
		return toDisposable(() => {
			this._sections = this._sections.filter(candidate => candidate !== section);
			this._onDidChangeSections.fire();
		});
	}

	requestOpenSession(request: ICloudProjectSessionOpenRequest): void {
		this._onDidRequestOpenSession.fire(request);
	}

	mayOpeningSend(sessionId: string): boolean {
		return this.wouldOpeningSend(sessionId) ?? true;
	}

	wouldOpeningSend(sessionId: string): boolean | undefined {
		return this._sendCheck?.(sessionId);
	}

	registerSendCheck(check: (sessionId: string) => boolean, onDidChange: Event<unknown>): IDisposable {
		this._sendCheck = check;
		const listener = onDidChange(() => this._onDidChangeSendCheck.fire());
		this._onDidChangeSendCheck.fire();
		return toDisposable(() => {
			listener.dispose();
			if (this._sendCheck === check) {
				this._sendCheck = undefined;
				this._onDidChangeSendCheck.fire();
			}
		});
	}
}

registerSingleton(ICloudProjectsService, CloudProjectsService, InstantiationType.Delayed);
