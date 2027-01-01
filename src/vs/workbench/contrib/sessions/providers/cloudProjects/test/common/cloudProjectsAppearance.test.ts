/*---------------------------------------------------------------------------------------------
 *  Copyright (c) Microsoft Corporation. All rights reserved.
 *  Licensed under the MIT License. See License.txt in the project root for license information.
 *--------------------------------------------------------------------------------------------*/

import assert from 'assert';
import { Codicon } from '../../../../../../../base/common/codicons.js';
import { ensureNoDisposablesAreLeakedInTestSuite } from '../../../../../../../base/test/common/utils.js';
import { cloudProjectCodicon, cloudProjectColors, cloudProjectIcon, cloudProjectIconGroups, searchCloudProjectIcons } from '../../common/cloudProjectsAppearance.js';

/** The identifiers the service stores, in display order. A project may have any of them, so none can go away. */
const storedIcons: readonly (readonly [title: string, ids: string])[] = [
	['AI & science', 'Bot Sparkles Sparkle Wand WandSparkles Brain BrainCircuit Lightbulb Zap Target Crosshair Infinity Rocket Telescope Microscope Binoculars Radar Satellite Orbit Astroid Atom Dna Magnet FlaskConical TestTube TestTubes Radiation Percent Pi Radical Variable'],
	['Code', 'Code CodeXml Braces Terminal Bug GitBranch GitMerge GitPullRequest GitCommitHorizontal Binary Blocks Boxes Box Package PackageOpen Component Puzzle Layers Workflow Webhook Container AppWindow Link'],
	['Tech', 'Database Server Cpu HardDrive MemoryStick CircuitBoard Network Cable Plug Cloud Globe Earth Wifi Router RadioTower Monitor Computer Laptop LaptopMinimal Smartphone Tablet Keyboard Mouse Webcam Watch Save Disc CassetteTape Videotape Fan Printer Speaker Tv TvMinimal Usb Bluetooth Projector MonitorSpeaker Gamepad'],
	['Security & health', 'Shield ShieldCheck ShieldLock Lock LockKeyhole Key KeyRound FingerprintPattern Vault Eye Siren BadgeCheck Activity HeartPulse Stethoscope Pill Syringe Bandage Thermometer ThermometerSnowflake Hospital Cross BriefcaseMedical Ambulance'],
	['Data & planning', 'Gauge ChartLine ChartBar ChartColumn ChartPie ChartArea ChartScatter ChartSpline Sigma Calculator Sheet TableCellsSplit LayoutDashboard LayoutTemplate Kanban Calendar Calendar1 CalendarDays CalendarFold Clock Clock3 AlarmClock Timer Hourglass'],
	['Docs & writing', 'BookOpen Book BookMarked BookHeart Library SquareLibrary Notebook NotebookPen NotebookText NotepadText Newspaper ScrollText Scroll Feather Pen PencilSparkles Highlighter Quote Languages Signature StickyNote Clipboard ClipboardList ClipboardCheck ListChecks ListTodo Paperclip FileText FileCode Folder Archive'],
	['Communication & media', 'Inbox Mail Mailbox MessageSquare MessagesSquare MessageCircle Send AtSign Bell Megaphone Podium Phone Headset Rss Camera Aperture Image Images Album Video Film Clapperboard Drama Spotlight Mic MicVocal Headphones AudioWaveform Radio Music Music4 Guitar Piano Voicemail PhoneCall SatelliteDish Antenna MessageSquareQuote Speech Mails MicAudioLines'],
	['Art & design', 'Palette Brush Paintbrush PaintBucket PaintRoller SprayCan Pipette SwatchBook PenTool SplinePointer Shapes Ruler DraftingCompass Origami Sticker Wallpaper Heart Gem Diamond Hexagon Triangle Cylinder Eraser'],
	['People & play', 'User Users Contact IdCard Handshake HeartHandshake HandHeart Baby PersonStanding Accessibility FaceSlightlySmiling FaceGrinning Ghost Skull Ear Glasses Footprints Crown Award Medal Trophy GraduationCap School Backpack Gamepad2 Joystick Dice5 ToyBrick Balloon RollerCoaster Volleyball SportShoe Dumbbell Weight Sword Swords Bomb Hand HandMetal ThumbsUp HandFist HandHelping UserRound UsersRound FaceAngry FaceExpressionless FaceNeutral FaceSlightlyFrowning PartyPopper Dices Spade Club ChessPawn HatGlasses'],
	['Work & money', 'Briefcase BriefcaseBusiness Building Building2 Store Factory Warehouse Landmark Hotel House HouseHeart HouseWifi Sofa Castle Tent Scale Gavel Stamp CreditCard Wallet WalletMinimal Banknote Coins PiggyBank Receipt ShoppingCart ShoppingBag ShoppingBasket PaperBag Tag Tags Barcode QrCode Ticket Tickets Gift Shirt DollarSign Euro PoundSterling JapaneseYen IndianRupee Bitcoin HandCoins Pin'],
	['Travel', 'Map MapPin Locate Navigation2 Compass Route Signpost Milestone Flag Plane PlaneTakeoff Car CarFront Bus TrainFront Bike Motorbike Truck Ship ShipWheel Anchor Luggage BusFront TramFront Sailboat CarTaxiFront Tractor Caravan Fuel PlaneLanding TrainTrack Scooter Helicopter'],
	['Tools', 'Wrench Hammer Pickaxe Shovel Axe Drill Scissors Toolbox Bolt Cog Settings Construction Cone HardHat BrickWall Flashlight Broom BrushCleaning Recycle'],
	['Home', 'Lamp LampDesk LampCeiling LampFloor Bed BedDouble Bath ShowerHead Toilet Refrigerator Microwave WashingMachine CookingPot Armchair Heater AirVent Blinds DoorOpen DoorClosed Fence'],
	['Nature & animals', 'Leaf Sprout TreePine TreeDeciduous Trees Flower Flower2 Rose Clover Mountain MountainSnow WavesHorizontal WavesVertical Droplet Flame Snowflake Sun SunMedium Moon MoonStar Star CloudSun CloudMoon CloudRain CloudLightning Rainbow Wind Umbrella Parasol Shell Bird Birdhouse Cat Dog PawPrint Bone Rabbit Squirrel Rat Panda Turtle Snail Fish FishSymbol Shrimp CloudSnow CloudDrizzle CloudHail CloudFog Sunrise Sunset Tornado ThermometerSun Haze TreePalm TentTree Worm'],
	['Food & drink', 'Coffee CupSoda GlassWater Milk Wine Martini Beer Pizza Hamburger Sandwich Croissant Soup Beef Egg EggFried Apple Cherry Citrus Banana Carrot Broccoli Cookie Cake CakeSlice Donut Candy Lollipop IceCreamCone Popcorn UtensilsCrossed ChefHat Utensils Salad Grape Drumstick Ham Wheat Nut IceCreamBowl Vegan'],
];

suite('Cloud Projects appearance', () => {
	ensureNoDisposablesAreLeakedInTestSuite();

	test('offers every icon in order, each with its own shape', () => {
		const ids = storedIcons.flatMap(([, ids]) => ids.split(' '));
		const shapes = ids.map(id => cloudProjectIcon(id));
		assert.deepStrictEqual({
			groups: cloudProjectIconGroups.map(group => [group.title, group.icons.map(icon => icon.id).join(' ')]),
			count: ids.length,
			unresolved: ids.filter((id, index) => shapes[index].id !== id),
			malformed: shapes.filter(shape => !/^M[\dMmLlHhVvCcSsQqTtAaZz ,.-]+$/.test(shape.path)).map(shape => shape.id),
			distinctShapes: new Set(shapes.map(shape => shape.path)).size,
		}, { groups: storedIcons, count: 504, unresolved: [], malformed: [], distinctShapes: 504 });
	});

	test('splits identifiers into words and digits', () => {
		assert.deepStrictEqual(
			['WandSparkles', 'Calendar1', 'Gamepad2', 'CodeXml', 'Tv', 'AtSign'].map(id => cloudProjectIcon(id).label),
			['Wand Sparkles', 'Calendar 1', 'Gamepad 2', 'Code Xml', 'Tv', 'At Sign']);
	});

	test('searches the group title, the identifier and the label', () => {
		const search = (query: string) => searchCloudProjectIcons(query).map(group => `${group.title}: ${group.icons.length > 6 ? group.icons.length : group.icons.map(icon => icon.id).join(' ')}`);
		assert.deepStrictEqual({
			empty: searchCloudProjectIcons('  ') === cloudProjectIconGroups,
			group: search('& DRINK'),
			id: search('wandspark'),
			label: search('wand spark'),
			digits: search('clock 3'),
			none: search('nothing like this'),
		}, {
			empty: true,
			group: ['Food & drink: 40'],
			id: ['AI & science: WandSparkles'],
			label: ['AI & science: WandSparkles'],
			digits: ['Data & planning: Clock3'],
			none: [],
		});
	});

	test('offers the named colors in order', () => {
		assert.deepStrictEqual(cloudProjectColors.map(color => [color.id, color.label]), [
			['neutral', 'Gray'], ['green', 'Green'], ['blue', 'Blue'], ['violet', 'Purple'], ['pink', 'Pink'], ['red', 'Red'], ['orange', 'Orange'], ['yellow', 'Yellow'],
		]);
	});

	test('falls back to the layers codicon where only a codicon fits', () => {
		assert.deepStrictEqual(
			['Bug', 'Rocket', 'Layers', 'Croissant', 'NotAnIcon', undefined].map(id => cloudProjectCodicon(id)),
			[Codicon.bug, Codicon.rocket, Codicon.layers, Codicon.layers, Codicon.layers, Codicon.layers]);
	});
});
