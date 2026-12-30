/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { mkdir } from 'node:fs/promises';
import { chromium } from 'playwright';

const port = process.argv[2];
if (!port || !/^\d+$/.test(port)) {
	throw new Error('Usage: node scripts/cloud-projects-capture.mjs <CDP port>');
}

const output = '.build/cloud-projects-capture';
await mkdir(output, { recursive: true });
const browser = await chromium.connectOverCDP(`http://127.0.0.1:${port}`);
const pages = browser.contexts().flatMap(context => context.pages());
const page = pages.find(candidate => candidate.url().includes('workbench')) ?? pages[0];
if (!page) {
	throw new Error('No Agents Window page found.');
}

const requests = [];
page.on('request', request => {
	if (request.url().includes('/takeoff/api/v1')) {
		requests.push(request.url());
	}
});
await page.route('**/takeoff/api/v1/**', route => route.abort());

const tree = page.getByRole('tree', { name: 'Cloud Projects' });
await tree.waitFor({ state: 'visible', timeout: 60_000 });
const item = name => tree.getByRole('treeitem', { name, exact: true });
const projects = item('My Projects');
if (await projects.getAttribute('aria-expanded') !== 'true') {
	await projects.click();
}
const project = item('Aster editor');
await project.waitFor({ state: 'visible' });
if (await project.getAttribute('aria-expanded') !== 'true') {
	await project.click();
}
await item('Inbox').waitFor({ state: 'visible' });
await page.screenshot({ path: `${output}/desktop-project-tree.png` });

const sections = [
	['Inbox', 'inbox', 'Inbox'],
	['Manage Workers', 'workers', 'Workers'],
	['Overview', 'overview', 'Overview'],
	['Library', 'library', 'Library'],
	['Automations', 'automations', 'Automations'],
	['Settings', 'settings', 'Aster editor Settings'],
];
const failures = [];
for (const [label, filename, heading] of sections) {
	try {
		await item(label).dblclick();
		await page.getByRole('heading', { name: heading, exact: true }).waitFor({ state: 'visible', timeout: 15_000 });
		await page.screenshot({ path: `${output}/desktop-${filename}.png` });
		console.log(`Captured ${filename}`);
	} catch (error) {
		failures.push(`${label}: ${error.message}`);
	} finally {
		const close = page.getByRole('button', { name: /Close Modal Editor/ });
		if (await close.isVisible()) {
			await close.click();
		} else {
			await page.keyboard.press('Escape');
		}
	}
}
await page.unroute('**/takeoff/api/v1/**');
await browser.close();
if (requests.length || failures.length) {
	throw new Error([...failures, ...(requests.length ? ['The UI attempted to request the real service.'] : [])].join('\n'));
}
