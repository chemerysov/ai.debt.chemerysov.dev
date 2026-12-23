// The card that names a loan when a cabinet of the opening is pointed at (pnpm build first).
//   node test/hover.mjs [folder]
import { chromium, firefox, webkit } from "playwright";
import { mkdir } from "node:fs/promises";
import { serve } from "../tools/serve.mjs";

const out = process.argv[2] ?? "test/shots";
await mkdir(out, { recursive: true });
const own = await serve();
for (const [name, type] of Object.entries({ chromium, firefox, webkit })) {
	const browser = await type.launch();
	const page = await browser.newPage({ viewport: { width: 1440, height: 900 } });
	const errors = [];
	page.on("console", (m) => m.type() === "error" && errors.push(m.text()));
	page.on("pageerror", (e) => errors.push(String(e)));
	await page.goto(own.url + "/", { waitUntil: "networkidle" });
	const cabs = await page.$$(".hall-wide .cab");
	const card = page.locator(".hall-wide .hall-card");
	const seen = [];
	for (const i of [0, 4, 12]) {
		await (await cabs[i].$(".front")).hover();
		seen.push((await card.isVisible()) ? (await card.innerText()).split("\n")[0] : "hidden");
		if (i === 4) await page.screenshot({ path: `${out}/hover-${name}.png`, clip: { x: 0, y: 0, width: 1440, height: 760 } });
	}
	await page.mouse.move(700, 80);
	const gone = !(await card.isVisible());
	console.log(name, seen.join(" | "), gone ? "hides" : "STAYS", errors.length ? errors.join(" | ") : "no errors");
	await browser.close();
}
own.close();
