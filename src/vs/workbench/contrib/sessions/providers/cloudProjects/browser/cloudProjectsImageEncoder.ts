/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { mainWindow } from '../../../../../../base/browser/window.js';
import { CLOUD_PROJECTS_MAX_IMAGE_BYTES, CLOUD_PROJECTS_UPLOAD_CONTENT_TYPE, CloudProjectsImageProblem, planCloudProjectsImageSize } from '../common/cloudProjectsImages.js';

const qualities = [0.9, 0.8, 0.7, 0.55];
const scales = [1, 0.75, 0.5, 0.35];

export class CloudProjectsImageError extends Error {
	constructor(readonly problem: CloudProjectsImageProblem) {
		super(problem);
	}
}

async function decode(data: Uint8Array, mimeType: string): Promise<ImageBitmap> {
	try {
		return await mainWindow.createImageBitmap(new Blob([data as Uint8Array<ArrayBuffer>], { type: mimeType }));
	} catch {
		throw new CloudProjectsImageError('unreadable');
	}
}

function toJpeg(canvas: HTMLCanvasElement, quality: number): Promise<Uint8Array | undefined> {
	return new Promise(resolve => canvas.toBlob(async blob => resolve(blob ? new Uint8Array(await blob.arrayBuffer()) : undefined), CLOUD_PROJECTS_UPLOAD_CONTENT_TYPE, quality));
}

/**
 * Re-encodes an image as JPEG within the service's size limits. Drawing it to a canvas drops its metadata;
 * it is scaled down, then compressed harder, until it is small enough.
 */
export async function reencodeCloudProjectsImage(data: Uint8Array, mimeType: string): Promise<Uint8Array> {
	const bitmap = await decode(data, mimeType);
	try {
		const canvas = mainWindow.document.createElement('canvas');
		const context = canvas.getContext('2d');
		if (!context) {
			throw new CloudProjectsImageError('unreadable');
		}
		for (const scale of scales) {
			const size = planCloudProjectsImageSize(bitmap.width, bitmap.height, scale);
			canvas.width = size.width;
			canvas.height = size.height;
			// JPEG has no transparency.
			context.fillStyle = '#fff';
			context.fillRect(0, 0, size.width, size.height);
			context.drawImage(bitmap, 0, 0, size.width, size.height);
			for (const quality of qualities) {
				const encoded = await toJpeg(canvas, quality);
				if (encoded && encoded.byteLength <= CLOUD_PROJECTS_MAX_IMAGE_BYTES) {
					return encoded;
				}
			}
		}
		throw new CloudProjectsImageError('tooLarge');
	} finally {
		bitmap.close();
	}
}
