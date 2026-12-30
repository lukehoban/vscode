/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

/*
 * Rules for the images a message can carry. The service takes JPEG images of at most 1 MiB and 2,000,000
 * pixels each, with metadata stripped, so every image is re-encoded before it is uploaded. These limits come
 * from the service's existing clients, not from code that can be read here.
 */

/** Image types the editor can decode and so re-encode. */
const supportedImageTypes = new Set(['image/png', 'image/jpeg', 'image/jpg', 'image/gif', 'image/webp', 'image/bmp']);

export const CLOUD_PROJECTS_MAX_IMAGE_BYTES = 1024 * 1024;
export const CLOUD_PROJECTS_MAX_IMAGE_PIXELS = 2_000_000;
export const CLOUD_PROJECTS_UPLOAD_CONTENT_TYPE = 'image/jpeg';

export function isSupportedCloudProjectsImageType(mimeType: string | undefined): boolean {
	return !!mimeType && supportedImageTypes.has(mimeType.toLowerCase());
}

/** The size to draw an image at so it has no more pixels than allowed, keeping its proportions. */
export function planCloudProjectsImageSize(width: number, height: number, scale = 1): { readonly width: number; readonly height: number } {
	const pixels = width * height;
	const fit = pixels > CLOUD_PROJECTS_MAX_IMAGE_PIXELS ? Math.sqrt(CLOUD_PROJECTS_MAX_IMAGE_PIXELS / pixels) : 1;
	const factor = fit * scale;
	return { width: Math.max(1, Math.floor(width * factor)), height: Math.max(1, Math.floor(height * factor)) };
}

export type CloudProjectsImageProblem = 'tooMany' | 'tooLarge' | 'wrongType' | 'unreadable';

/** What a set of pasted images may not do, before any is uploaded: at most the allowed count, and only types that can be re-encoded. */
export function checkCloudProjectsImageTypes(mimeTypes: readonly (string | undefined)[], maxCount: number): CloudProjectsImageProblem | undefined {
	if (mimeTypes.length > maxCount) {
		return 'tooMany';
	}
	return mimeTypes.every(isSupportedCloudProjectsImageType) ? undefined : 'wrongType';
}
