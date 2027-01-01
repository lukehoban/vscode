/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import { Codicon } from '../../../../../../base/common/codicons.js';
import { ThemeIcon } from '../../../../../../base/common/themables.js';
import { localize } from '../../../../../../nls.js';
import { asCssVariable, ColorIdentifier, registerColor } from '../../../../../../platform/theme/common/colorRegistry.js';
import { lucideIconGroups } from './lucide/lucideIcons.js';

/** The shape of a project icon, as stroked SVG path data for a 24 by 24 view box. */
export interface ICloudProjectIcon {
	/** The exact, case-sensitive identifier that the service stores. */
	readonly id: string;
	readonly label: string;
	readonly path: string;
}

export interface ICloudProjectIconGroup {
	readonly title: string;
	readonly icons: readonly ICloudProjectIcon[];
}

export interface ICloudProjectColor {
	/** The exact value that the service stores. */
	readonly id: string;
	readonly label: string;
	readonly color: ColorIdentifier;
}

/** Splits an identifier into words and numbers: `Calendar1` becomes "Calendar 1". */
function getIconLabel(id: string): string {
	return id.replace(/(?<=[a-z])(?=[A-Z0-9])|(?<=[A-Z0-9])(?=[A-Z][a-z])|(?<=[0-9])(?=[A-Za-z])/g, ' ');
}

function createGroup(title: string, shapes: Readonly<Record<string, string>>): ICloudProjectIconGroup {
	return { title, icons: Object.entries(shapes).map(([id, path]) => ({ id, label: getIconLabel(id), path })) };
}

/** The icons a user can choose from, in display order. */
export const cloudProjectIconGroups: readonly ICloudProjectIconGroup[] = [
	createGroup(localize('cloudProjects.icons.aiAndScience', "AI & science"), lucideIconGroups.aiAndScience),
	createGroup(localize('cloudProjects.icons.code', "Code"), lucideIconGroups.code),
	createGroup(localize('cloudProjects.icons.tech', "Tech"), lucideIconGroups.tech),
	createGroup(localize('cloudProjects.icons.securityAndHealth', "Security & health"), lucideIconGroups.securityAndHealth),
	createGroup(localize('cloudProjects.icons.dataAndPlanning', "Data & planning"), lucideIconGroups.dataAndPlanning),
	createGroup(localize('cloudProjects.icons.docsAndWriting', "Docs & writing"), lucideIconGroups.docsAndWriting),
	createGroup(localize('cloudProjects.icons.communicationAndMedia', "Communication & media"), lucideIconGroups.communicationAndMedia),
	createGroup(localize('cloudProjects.icons.artAndDesign', "Art & design"), lucideIconGroups.artAndDesign),
	createGroup(localize('cloudProjects.icons.peopleAndPlay', "People & play"), lucideIconGroups.peopleAndPlay),
	createGroup(localize('cloudProjects.icons.workAndMoney', "Work & money"), lucideIconGroups.workAndMoney),
	createGroup(localize('cloudProjects.icons.travel', "Travel"), lucideIconGroups.travel),
	createGroup(localize('cloudProjects.icons.tools', "Tools"), lucideIconGroups.tools),
	createGroup(localize('cloudProjects.icons.home', "Home"), lucideIconGroups.home),
	createGroup(localize('cloudProjects.icons.natureAndAnimals', "Nature & animals"), lucideIconGroups.natureAndAnimals),
	createGroup(localize('cloudProjects.icons.foodAndDrink', "Food & drink"), lucideIconGroups.foodAndDrink),
];

const iconsById: ReadonlyMap<string, ICloudProjectIcon> = new Map(cloudProjectIconGroups.flatMap(group => group.icons.map(icon => [icon.id, icon])));

/** The icon shown for a project that has none, or one that isn't known. */
export const cloudProjectFallbackIcon: ICloudProjectIcon = { id: 'Layers', label: getIconLabel('Layers'), path: lucideIconGroups.code.Layers };

/** Finds the shape for an icon identifier from the service; a missing or unknown one gets {@link cloudProjectFallbackIcon}. */
export function cloudProjectIcon(id: string | undefined): ICloudProjectIcon {
	return (id !== undefined ? iconsById.get(id) : undefined) ?? cloudProjectFallbackIcon;
}

/** Finds icons by the title of their group, which matches the whole group, or by their identifier or label. */
export function searchCloudProjectIcons(query: string): readonly ICloudProjectIconGroup[] {
	const needle = query.trim().toLowerCase();
	if (!needle) {
		return cloudProjectIconGroups;
	}
	return cloudProjectIconGroups
		.map(group => group.title.toLowerCase().includes(needle)
			? group
			: { title: group.title, icons: group.icons.filter(icon => icon.id.toLowerCase().includes(needle) || icon.label.toLowerCase().includes(needle)) })
		.filter(group => group.icons.length > 0);
}

/** The codicons that resemble an icon closely enough to stand in for it. */
const similarCodicons: readonly (readonly [codicon: ThemeIcon, ids: readonly string[]])[] = [
	[Codicon.robot, ['Bot']],
	[Codicon.sparkle, ['Sparkles', 'Sparkle']],
	[Codicon.wand, ['Wand', 'WandSparkles']],
	[Codicon.lightbulb, ['Lightbulb', 'Lamp', 'LampDesk', 'LampCeiling', 'LampFloor']],
	[Codicon.zap, ['Zap', 'Plug', 'CloudLightning']],
	[Codicon.target, ['Target', 'Crosshair', 'Locate']],
	[Codicon.rocket, ['Rocket']],
	[Codicon.telescope, ['Telescope', 'Binoculars']],
	[Codicon.broadcast, ['Radar', 'Satellite', 'SatelliteDish', 'Wifi', 'Radio']],
	[Codicon.radioTower, ['RadioTower', 'Antenna', 'Router']],
	[Codicon.magnet, ['Magnet']],
	[Codicon.beaker, ['FlaskConical', 'TestTube', 'TestTubes', 'Microscope']],
	[Codicon.percentage, ['Percent']],
	[Codicon.symbolVariable, ['Variable', 'Pi', 'Radical', 'Sigma']],
	[Codicon.code, ['Code', 'CodeXml']],
	[Codicon.json, ['Braces']],
	[Codicon.terminal, ['Terminal']],
	[Codicon.bug, ['Bug']],
	[Codicon.gitBranch, ['GitBranch']],
	[Codicon.gitMerge, ['GitMerge']],
	[Codicon.gitPullRequest, ['GitPullRequest']],
	[Codicon.gitCommit, ['GitCommitHorizontal']],
	[Codicon.fileBinary, ['Binary']],
	[Codicon.extensions, ['Blocks', 'Boxes', 'Component', 'Puzzle', 'ToyBrick']],
	[Codicon.package, ['Box', 'Package', 'PackageOpen', 'Container']],
	[Codicon.typeHierarchy, ['Workflow', 'Network']],
	[Codicon.window, ['AppWindow']],
	[Codicon.link, ['Link', 'Webhook']],
	[Codicon.database, ['Database', 'HardDrive', 'Cylinder']],
	[Codicon.server, ['Server']],
	[Codicon.chip, ['Cpu', 'MemoryStick']],
	[Codicon.circuitBoard, ['CircuitBoard', 'BrainCircuit']],
	[Codicon.cloud, ['Cloud', 'CloudSun', 'CloudMoon', 'CloudRain', 'CloudSnow', 'CloudDrizzle', 'CloudHail', 'CloudFog', 'Haze']],
	[Codicon.globe, ['Globe', 'Earth']],
	[Codicon.deviceDesktop, ['Monitor', 'Computer', 'Laptop', 'LaptopMinimal', 'Tv', 'TvMinimal', 'MonitorSpeaker']],
	[Codicon.deviceMobile, ['Smartphone', 'Tablet']],
	[Codicon.recordKeys, ['Keyboard']],
	[Codicon.deviceCameraVideo, ['Webcam', 'Video', 'Projector']],
	[Codicon.save, ['Save']],
	[Codicon.unmute, ['Speaker']],
	[Codicon.game, ['Gamepad', 'Gamepad2', 'Joystick']],
	[Codicon.shield, ['Shield', 'ShieldCheck', 'ShieldLock']],
	[Codicon.lock, ['Lock', 'LockKeyhole', 'Vault']],
	[Codicon.key, ['Key', 'KeyRound']],
	[Codicon.eye, ['Eye']],
	[Codicon.verified, ['BadgeCheck']],
	[Codicon.pulse, ['Activity', 'HeartPulse']],
	[Codicon.dashboard, ['Gauge', 'LayoutDashboard']],
	[Codicon.graphLine, ['ChartLine', 'ChartSpline']],
	[Codicon.graph, ['ChartBar', 'ChartColumn', 'ChartArea']],
	[Codicon.pieChart, ['ChartPie']],
	[Codicon.graphScatter, ['ChartScatter']],
	[Codicon.table, ['Sheet', 'TableCellsSplit']],
	[Codicon.layout, ['LayoutTemplate']],
	[Codicon.project, ['Kanban']],
	[Codicon.calendar, ['Calendar', 'Calendar1', 'CalendarDays', 'CalendarFold']],
	[Codicon.clockface, ['Clock', 'Clock3', 'AlarmClock', 'Timer', 'Hourglass']],
	[Codicon.watch, ['Watch']],
	[Codicon.book, ['BookOpen', 'Book', 'BookHeart']],
	[Codicon.bookmark, ['BookMarked', 'Album']],
	[Codicon.library, ['Library', 'SquareLibrary']],
	[Codicon.notebook, ['Notebook', 'NotebookPen', 'NotebookText']],
	[Codicon.note, ['NotepadText', 'StickyNote', 'Sticker']],
	[Codicon.fileText, ['ScrollText', 'Scroll', 'Newspaper', 'FileText', 'Receipt']],
	[Codicon.edit, ['Feather', 'Pen', 'Highlighter', 'Signature', 'PenTool']],
	[Codicon.editSparkle, ['PencilSparkles']],
	[Codicon.quote, ['Quote']],
	[Codicon.clippy, ['Clipboard']],
	[Codicon.tasklist, ['ClipboardList', 'ClipboardCheck', 'ListTodo']],
	[Codicon.checklist, ['ListChecks']],
	[Codicon.attach, ['Paperclip']],
	[Codicon.fileCode, ['FileCode']],
	[Codicon.folder, ['Folder']],
	[Codicon.archive, ['Archive']],
	[Codicon.inbox, ['Inbox']],
	[Codicon.mail, ['Mail', 'Mailbox', 'Mails']],
	[Codicon.comment, ['MessageSquare', 'MessageCircle']],
	[Codicon.commentDiscussion, ['MessagesSquare', 'Speech']],
	[Codicon.commentDiscussionQuote, ['MessageSquareQuote']],
	[Codicon.send, ['Send']],
	[Codicon.mention, ['AtSign']],
	[Codicon.bell, ['Bell', 'Siren']],
	[Codicon.megaphone, ['Megaphone']],
	[Codicon.callOutgoing, ['Phone', 'PhoneCall']],
	[Codicon.rss, ['Rss']],
	[Codicon.deviceCamera, ['Camera', 'Aperture']],
	[Codicon.fileMedia, ['Image', 'Images', 'Wallpaper', 'Film', 'Clapperboard']],
	[Codicon.mic, ['Mic', 'MicVocal', 'MicAudioLines']],
	[Codicon.voiceMode, ['AudioWaveform']],
	[Codicon.music, ['Music', 'Music4', 'Headphones', 'Guitar']],
	[Codicon.piano, ['Piano']],
	[Codicon.symbolColor, ['Palette', 'SwatchBook', 'Pipette']],
	[Codicon.paintcan, ['Brush', 'Paintbrush', 'PaintBucket', 'PaintRoller', 'SprayCan']],
	[Codicon.symbolMisc, ['Shapes']],
	[Codicon.symbolRuler, ['Ruler', 'DraftingCompass']],
	[Codicon.heart, ['Heart', 'HandHeart', 'HeartHandshake']],
	[Codicon.ruby, ['Gem', 'Diamond']],
	[Codicon.triangleUp, ['Triangle']],
	[Codicon.eraser, ['Eraser']],
	[Codicon.person, ['User', 'UserRound', 'PersonStanding', 'Baby']],
	[Codicon.organization, ['Users', 'UsersRound', 'Handshake']],
	[Codicon.account, ['Contact', 'IdCard']],
	[Codicon.smiley, ['FaceSlightlySmiling', 'FaceGrinning', 'FaceNeutral', 'FaceExpressionless', 'FaceSlightlyFrowning', 'FaceAngry']],
	[Codicon.trophy, ['Trophy', 'Award', 'Medal', 'Crown']],
	[Codicon.mortarBoard, ['GraduationCap', 'School']],
	[Codicon.thumbsup, ['ThumbsUp']],
	[Codicon.law, ['Scale', 'Gavel']],
	[Codicon.briefcase, ['Briefcase', 'BriefcaseBusiness', 'BriefcaseMedical', 'Luggage']],
	[Codicon.home, ['House', 'HouseHeart', 'HouseWifi', 'Hotel', 'Building', 'Building2', 'Store', 'Warehouse', 'Landmark', 'Birdhouse']],
	[Codicon.creditCard, ['CreditCard', 'Wallet', 'WalletMinimal', 'Banknote']],
	[Codicon.tag, ['Tag', 'Tags', 'Ticket', 'Tickets']],
	[Codicon.gift, ['Gift']],
	[Codicon.jersey, ['Shirt']],
	[Codicon.pin, ['Pin']],
	[Codicon.map, ['Map', 'Route']],
	[Codicon.location, ['MapPin']],
	[Codicon.compass, ['Compass', 'Navigation2']],
	[Codicon.milestone, ['Signpost', 'Milestone']],
	[Codicon.flag, ['Flag']],
	[Codicon.wrench, ['Wrench', 'Drill', 'Bolt']],
	[Codicon.tools, ['Hammer', 'Pickaxe', 'Shovel', 'Axe', 'Toolbox', 'Construction']],
	[Codicon.screenCut, ['Scissors']],
	[Codicon.settingsGear, ['Cog', 'Settings']],
	[Codicon.clearAll, ['Broom', 'BrushCleaning']],
	[Codicon.sync, ['Recycle']],
	[Codicon.flame, ['Flame', 'Heater']],
	[Codicon.star, ['Star']],
	[Codicon.colorMode, ['Sun', 'SunMedium', 'Moon', 'MoonStar']],
	[Codicon.squirrel, ['Squirrel']],
	[Codicon.fish1Neutral, ['Fish', 'FishSymbol']],
	[Codicon.coffee, ['Coffee', 'CupSoda']],
];

const codiconsByIconId: ReadonlyMap<string, ThemeIcon> = new Map(similarCodicons.flatMap(([codicon, ids]) => ids.map(id => [id, codicon])));

/** The closest codicon, for the places that can only show a {@link ThemeIcon}. An icon without a counterpart gets the layers codicon. */
export function cloudProjectCodicon(id: string | undefined): ThemeIcon {
	return (id !== undefined ? codiconsByIconId.get(id) : undefined) ?? Codicon.layers;
}

/** The colors a user can choose from, in display order. */
export const cloudProjectColors: readonly ICloudProjectColor[] = [
	{
		id: 'neutral', label: localize('cloudProjects.color.gray', "Gray"),
		color: registerColor('cloudProjects.iconGray', { dark: '#9DA5B4', light: '#626A73', hcDark: '#C5CBD3', hcLight: '#454C54' }, localize('cloudProjects.iconGray', "The color of a gray project icon.")),
	},
	{
		id: 'green', label: localize('cloudProjects.color.green', "Green"),
		color: registerColor('cloudProjects.iconGreen', { dark: '#4CC38A', light: '#1A7F37', hcDark: '#6FE0A6', hcLight: '#0B5A23' }, localize('cloudProjects.iconGreen', "The color of a green project icon.")),
	},
	{
		id: 'blue', label: localize('cloudProjects.color.blue', "Blue"),
		color: registerColor('cloudProjects.iconBlue', { dark: '#59A4F9', light: '#0969DA', hcDark: '#7CC0FF', hcLight: '#0A4A9E' }, localize('cloudProjects.iconBlue', "The color of a blue project icon, and of a project icon without a color.")),
	},
	{
		id: 'violet', label: localize('cloudProjects.color.purple', "Purple"),
		color: registerColor('cloudProjects.iconPurple', { dark: '#B48EF0', light: '#8250DF', hcDark: '#CDB0FF', hcLight: '#5A2BB0' }, localize('cloudProjects.iconPurple', "The color of a purple project icon.")),
	},
	{
		id: 'pink', label: localize('cloudProjects.color.pink', "Pink"),
		color: registerColor('cloudProjects.iconPink', { dark: '#F07CB8', light: '#BF3989', hcDark: '#FF9FD0', hcLight: '#8F1E62' }, localize('cloudProjects.iconPink', "The color of a pink project icon.")),
	},
	{
		id: 'red', label: localize('cloudProjects.color.red', "Red"),
		color: registerColor('cloudProjects.iconRed', { dark: '#F2716B', light: '#CF222E', hcDark: '#FF9C96', hcLight: '#961019' }, localize('cloudProjects.iconRed', "The color of a red project icon.")),
	},
	{
		id: 'orange', label: localize('cloudProjects.color.orange', "Orange"),
		color: registerColor('cloudProjects.iconOrange', { dark: '#F0883E', light: '#BC4C00', hcDark: '#FFA65C', hcLight: '#7F3200' }, localize('cloudProjects.iconOrange', "The color of an orange project icon.")),
	},
	{
		id: 'yellow', label: localize('cloudProjects.color.yellow', "Yellow"),
		color: registerColor('cloudProjects.iconYellow', { dark: '#E2B93B', light: '#8A6100', hcDark: '#F5D565', hcLight: '#5F4200' }, localize('cloudProjects.iconYellow', "The color of a yellow project icon.")),
	},
];

/** The color shown for a project that has none, or one that isn't known. */
const fallbackColor: ColorIdentifier = 'cloudProjects.iconBlue';

/**
 * Turns a color from the service into a CSS color: a named color follows the theme, a plain hex color is used as it
 * is, and anything else gets the default color. The value is untrusted and ends up in styles, so it is never passed on otherwise.
 */
export function sanitizeCloudProjectColor(color: string | undefined): string {
	if (color !== undefined && /^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/iu.test(color)) {
		return color;
	}
	return asCssVariable(cloudProjectColors.find(candidate => candidate.id === color)?.color ?? fallbackColor);
}
