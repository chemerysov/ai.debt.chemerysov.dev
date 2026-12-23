// Renders files from the built site: the full report to PDF
// (dist/files/ai-data-center-debt.pdf), the preview image that links to the site show (dist/og-image.png) and the
// icon for phones' home screens (dist/apple-touch-icon.png, 180 px, square,
// since iOS rounds the corners itself).
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { chromium } from "playwright";
import { serve } from "./serve.mjs";

const site = await serve("dist");
// Without the flag, Chrome on Linux rounds the width of each letter to a pixel, and the PDF built on GitHub breaks its
// lines and pages elsewhere than one built on a Mac.
const browser = await chromium.launch({ args: ["--font-render-hinting=none"] });
// bypassCSP for the styles added below, which the site's policy would refuse.
const page = await browser.newPage({ bypassCSP: true, reducedMotion: "reduce" });
await mkdir("dist/files", { recursive: true });

// The report's fonts for paper, at fixed weights (tools/print_fonts.py). They stand in for the site's variable fonts,
// which Chrome would write into the PDF as drawings of letters.
const faces = [
	["Report Sans", "report-sans-400", "font-weight: 100 500; font-stretch: 100%"],
	["Report Sans", "report-sans-620", "font-weight: 501 900; font-stretch: 100%"],
	["Report Sans", "report-sans-wide-660", "font-weight: 100 900; font-stretch: 112%"],
	["Report Serif", "report-serif-400", "font-weight: 100 500"],
	["Report Serif", "report-serif-650", "font-weight: 501 900"],
	["Report Serif", "report-serif-400-italic", "font-weight: 100 900; font-style: italic"],
];
const fonts = (await Promise.all(faces.map(async ([family, file, rest]) =>
	`@font-face { font-family: "${family}"; src: url("data:font/woff2;base64,${(await readFile(`tools/fonts/${file}.woff2`)).toString("base64")}") format("woff2"); ${rest}; }`,
))).join("\n") + ':root { --sans: "Report Sans", "Archivo Variable", sans-serif !important; --serif: "Report Serif", "Source Serif 4 Variable", serif !important; }';

const jobs = [{ path: "/report/", file: "ai-data-center-debt.pdf" }];

try {
	// bypassCSP for the style below, which the site's policy would refuse.
	const og = await browser.newPage({ viewport: { width: 1200, height: 630 }, deviceScaleFactor: 1, reducedMotion: "reduce", bypassCSP: true });
	await og.goto(site.url + "/", { waitUntil: "networkidle" });
	await og.evaluate(() => document.fonts.ready);
	// The picture shows no menu.
	await og.addStyleTag({ content: ".menu-button { visibility: hidden }" });
	await og.screenshot({ path: "dist/og-image.png" });
	await og.close();
	console.log("dist/og-image.png");

	const icon = await browser.newPage({ viewport: { width: 180, height: 180 } });
	await icon.setContent(`<body style="margin:0"><img src="${site.url}/icon.svg" width="180" height="180" style="display:block"></body>`, { waitUntil: "load" });
	await icon.screenshot({ path: "dist/apple-touch-icon.png" });
	await icon.close();
	console.log("dist/apple-touch-icon.png");

	for (const job of jobs) {
		await page.goto(site.url + job.path, { waitUntil: "networkidle" });
		await page.emulateMedia({ media: "print" });
		// The foot of each page names its section.
		const names = await page.evaluate(() => [...document.querySelectorAll("[data-part] > .sec[id]")].map((el) => [el.id, el.querySelector("h2").lastChild.textContent.trim()]));
		const feet = names.map(([id, name]) => `@page s-${id} { @bottom-left { content: "AI data center debt \\2002 \\00b7 \\2002 ${name}"; } } @media print { [data-part="${id}"] { page: s-${id}; } }`).join("\n");
		await page.addStyleTag({ content: `${fonts}\n${feet}` });
		// The page's own print handler opens the notes and settles the charts.
		await page.evaluate(async () => {
			window.dispatchEvent(new Event("beforeprint"));
			await document.fonts.ready;
			// Quotation marks and apostrophes as a printer sets them.
			const texts = document.createTreeWalker(document.querySelector("main"), NodeFilter.SHOW_TEXT);
			while (texts.nextNode()) {
				const node = texts.currentNode;
				node.data = node.data.replace(/(^|[\s(\[\u2002])"/g, "$1\u201c").replaceAll('"', "\u201d").replaceAll("'", "\u2019");
			}
			// Links to the site's other pages name the site, not the server this build is printed from.
			const site = new URL(document.querySelector('link[rel="canonical"]').href).origin;
			for (const a of document.querySelectorAll("a[href]")) {
				const to = new URL(a.href instanceof SVGAnimatedString ? a.href.baseVal : a.href, location.href);
				if (to.origin === location.origin && to.pathname !== location.pathname) a.setAttribute("href", site + to.pathname + to.search + to.hash);
			}
		});
		const print = () => page.pdf({ preferCSSPageSize: true, printBackground: true, tagged: true, outline: true });
		const pages = (pdf) => (pdf.toString("latin1").match(/\/Type\s*\/Page[^s]/g) ?? []).length;
		// The page each part starts on, for the contents. Every part opens a new page, so it is one more than the pages of
		// the parts before it, each counted by printing it on its own.
		const parts = await page.$$eval("[data-part]", (els) => els.map((el) => el.dataset.part));
		const only = (part) => page.$$eval("[data-part]", (els, part) => els.forEach((el) => el.classList.toggle("no-print", part !== null && el.dataset.part !== part)), part);
		const starts = {};
		let at = 1;
		for (const part of parts) {
			starts[part] = at;
			await only(part);
			at += pages(await print());
		}
		await only(null);
		await page.$$eval("[data-page-of]", (els, starts) => els.forEach((el) => {
			if (!starts[el.dataset.pageOf]) throw new Error(`No part of the report called ${el.dataset.pageOf}`);
			el.textContent = starts[el.dataset.pageOf];
		}), starts);
		const pdf = await print();
		if (pages(pdf) !== at - 1) throw new Error(`The report has ${pages(pdf)} pages and its parts ${at - 1}: the contents would name the wrong ones`);
		await writeFile(`dist/files/${job.file}`, pdf);
		console.log(`dist/files/${job.file}, ${pages(pdf)} pages`);
	}
} finally {
	await browser.close();
	site.close();
}
