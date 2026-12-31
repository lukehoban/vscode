/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { createDecorator } from '../../../../../platform/instantiation/common/instantiation.js';
import { EditorInput } from '../../../../../workbench/common/editor/editorInput.js';
import { ICloudProjectSessionOpenRequest } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/browser/cloudProjectsService.js';
import { ICloudProject } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjects.js';

export const ICloudProjectsPagesService = createDecorator<ICloudProjectsPagesService>('cloudProjectsPagesService');

/** Shows the pages and conversations of a project in the side pane, beside the chat of its coordinator. */
export interface ICloudProjectsPagesService {
	readonly _serviceBrand: undefined;

	/** Whether the user last pressed a pointer rather than a key, so a page that opens now was asked for with the pointer. */
	readonly isPointerInput: boolean;

	/**
	 * Shows a page as a tab beside the coordinator chat of `project`. The chat is left alone when showing it could send
	 * something, and when the project has no coordinator chat of its own.
	 */
	openPage(project: ICloudProject, input: EditorInput): Promise<void>;

	/**
	 * Shows the coordinator chat of `project` with the tabs it last had beside it, or its Overview when there are none. As
	 * in {@link openPage}, a chat that could send something is left alone; the Overview then says so.
	 */
	openProject(project: ICloudProject): Promise<void>;

	/** Shows the coordinator chat of `project` with `page` still beside it, on the user's request: this may send undelivered messages. */
	openChatBeside(project: ICloudProject, page: EditorInput): Promise<void>;

	/** Shows a conversation: a project's own coordinator in the main area, any other one as a tab beside it. */
	openConversation(request: ICloudProjectSessionOpenRequest): Promise<void>;
}
