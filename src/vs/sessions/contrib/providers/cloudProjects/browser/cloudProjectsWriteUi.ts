/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { localize } from '../../../../../nls.js';
import { IDialogService } from '../../../../../platform/dialogs/common/dialogs.js';
import { INotificationService } from '../../../../../platform/notification/common/notification.js';
import { ICloudProjectsWriteUi } from '../../../../../workbench/contrib/sessions/providers/cloudProjects/common/cloudProjectsWriteRunner.js';

/** How a Cloud Projects write asks about an unknown outcome and reports a failure. */
export function createCloudProjectsWriteUi(dialogService: IDialogService, notificationService: INotificationService): ICloudProjectsWriteUi {
	return {
		confirmRetryAfterUnknownOutcome: async actionLabel => (await dialogService.confirm({
			type: 'warning',
			message: localize('cloudProjects.unknownOutcome.message', "The result of \"{0}\" is unknown.", actionLabel),
			detail: localize('cloudProjects.unknownOutcome.detail', "The connection failed before the service answered, so the change may or may not have been applied. Retrying sends the same request again, which the service applies at most once."),
			primaryButton: localize({ key: 'cloudProjects.unknownOutcome.retry', comment: ['&& denotes a mnemonic'] }, "&&Retry"),
			cancelButton: localize('cloudProjects.unknownOutcome.check', "Check First"),
		})).confirmed,
		showError: message => notificationService.error(message),
	};
}
