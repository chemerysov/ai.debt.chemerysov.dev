// Close-ups of every figure of a built page (pnpm build first), for checking the charts one by one.
//   node test/figs.mjs <path> <width> <folder>      ENGINE=webkit or firefox for another engine
import { chromium, firefox, webkit } from "playwright";
import { mkdir } from "node:fs/promises";
import { serve } from "../tools/serve.mjs";

const [path = "/report/", width = "1440", out = "test/shots/figs"] = process.argv.slice(2);
const own = await serve();
const browser = await { chromium, firefox, webkit }[process.env.ENGINE ?? "chromium"].launch();
await mkdir(out, { recursive: true });
const context = await browser.newContext({ viewport: { width: Number(width), height: 900 }, deviceScaleFactor: 1, reducedMotion: "reduce" });
const page = await context.newPage();
await page.goto(own.url + path, { waitUntil: "networkidle" });
await page.evaluate(() => document.fonts.ready);
let i = 0;
for (const figure of await page.$$("figure.fig, figure.breakdown")) {
	const title = await figure.$eval("h3, .whole", (e) => e.textContent.slice(0, 50));
	await figure.screenshot({ path: `${out}/fig-${String(i).padStart(2, "0")}.png` });
	console.log(i++, title);
}
await browser.close();
own.close();
