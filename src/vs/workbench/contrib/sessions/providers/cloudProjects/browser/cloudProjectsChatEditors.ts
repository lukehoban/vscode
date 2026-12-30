/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { isEqual } from '../../../../../../base/common/resources.js';
import { URI } from '../../../../../../base/common/uri.js';
import { ChatEditorInput } from '../../../../chat/browser/widgetHosts/editor/chatEditorInput.js';
import { EditorsOrder } from '../../../../../common/editor.js';
import { IEditorService } from '../../../../../services/editor/common/editorService.js';

/** Closes the editors that show the conversation with this resource. */
export async function closeCloudProjectsChatEditors(editorService: IEditorService, sessionResource: URI): Promise<void> {
	const editors = editorService.getEditors(EditorsOrder.MOST_RECENTLY_ACTIVE).filter(({ editor }) => editor instanceof ChatEditorInput && isEqual(editor.sessionResource, sessionResource));
	await editorService.closeEditors(editors);
}
