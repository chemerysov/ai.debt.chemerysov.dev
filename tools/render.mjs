// Renders files from the built site: the full report to PDF
// (dist/files/ai-data-center-debt.pdf), the preview image that links to the site show (dist/og-image.png) and the
// icon for phones' home screens (dist/apple-touch-icon.png, 180 px, square,
// since iOS rounds the corners itself).
import { mkdir } from "node:fs/promises";
import { chromium } from "playwright";
import { serve } from "./serve.mjs";

const site = await serve("dist");
const browser = await chromium.launch();
const page = await browser.newPage();
await mkdir("dist/files", { recursive: true });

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
		// The page's own print handler opens the notes and settles the charts.
		await page.evaluate(async () => {
			window.dispatchEvent(new Event("beforeprint"));
			await document.fonts.ready;
			// Links to the site's other pages name the site, not the server this build is printed from.
			const site = new URL(document.querySelector('link[rel="canonical"]').href).origin;
			for (const a of document.querySelectorAll("a[href]")) {
				const to = new URL(a.href);
				if (to.origin === location.origin && to.pathname !== location.pathname) a.href = site + to.pathname + to.search + to.hash;
			}
		});
		await page.pdf({ path: `dist/files/${job.file}`, preferCSSPageSize: true, printBackground: true, tagged: true, outline: true });
		console.log(`dist/files/${job.file}`);
	}
} finally {
	await browser.close();
	site.close();
}
