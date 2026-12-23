// The header that stays in view and the report's menu of sections (pnpm build first), in three engines and four
// widths: the header stays at the top, the menu names the section being read, a choice lands under the header and
// closes the menu, and Escape or a click elsewhere closes it too.
//   node test/chapters.mjs
import { chromium, firefox, webkit } from "playwright";
import { mkdir } from "node:fs/promises";
import { serve } from "../tools/serve.mjs";
const own = await serve();
const out = "test/shots";
await mkdir(out, { recursive: true });
for (const [name, type] of Object.entries({ chromium, firefox, webkit })) {
	const browser = await type.launch();
	for (const [size, width, height] of [["phone", 390, 844], ["tablet", 820, 1180], ["laptop", 1280, 800], ["wide", 1500, 900]]) {
		const page = await browser.newPage({ viewport: { width, height }, reducedMotion: "reduce" });
		const errors = [];
		page.on("pageerror", (e) => errors.push(String(e)));
		await page.goto(own.url + "/report/", { waitUntil: "networkidle" });
		await page.evaluate(() => document.fonts.ready);
		const r = {};
		// A click at the control's place: Playwright's own click first scrolls a sticky element's page in Chromium.
		const press = async () => {
			const box = await page.evaluate(() => { const b = document.querySelector(".chap summary").getBoundingClientRect(); return [b.left + 40, b.top + b.height / 2]; });
			await page.mouse.click(box[0], box[1]);
		};
		r.top0 = await page.evaluate(() => document.querySelector(".top").getBoundingClientRect().top);
		// Scroll into section 5 and read the header and the label.
		await page.evaluate(() => { const s = document.getElementById("empty"); scrollTo(0, s.getBoundingClientRect().top + scrollY + 400); });
		await page.waitForTimeout(250);
		r.stuck = await page.evaluate(() => Math.round(document.querySelector(".top").getBoundingClientRect().top));
		r.label = await page.evaluate(() => document.querySelector("[data-now]").textContent);
		r.bar = await page.evaluate(() => Math.round(document.querySelector(".top").getBoundingClientRect().height));
		r.barVar = await page.evaluate(() => getComputedStyle(document.documentElement).getPropertyValue("--bar").trim());
		await page.screenshot({ path: `${out}/chap-${size}-${name}-closed.png` });
		await press();
		await page.waitForTimeout(100);
		r.open = await page.evaluate(() => document.querySelector(".chap").open);
		r.current = await page.evaluate(() => document.querySelector(".chap a[aria-current]")?.textContent);
		r.listFits = await page.evaluate(() => { const b = document.querySelector(".chap ol").getBoundingClientRect(); return b.left >= 0 && b.right <= innerWidth + 0.5 && b.bottom <= innerHeight + 0.5; });
		await page.screenshot({ path: `${out}/chap-${size}-${name}-open.png` });
		await page.click('.chap a[href="#bad-year"]');
		await page.waitForTimeout(400);
		r.closed = await page.evaluate(() => !document.querySelector(".chap").open);
		r.landed = await page.evaluate(() => { const h = document.querySelector("#bad-year h2").getBoundingClientRect(); const bar = document.querySelector(".top").getBoundingClientRect().bottom; return Math.round(h.top - bar); });
		r.label2 = await page.evaluate(() => document.querySelector("[data-now]").textContent);
		// Escape and outside click close it.
		await press(); await page.keyboard.press("Escape");
		r.esc = await page.evaluate(() => !document.querySelector(".chap").open);
		await press(); await page.mouse.click(width / 2, height - 40);
		r.outside = await page.evaluate(() => !document.querySelector(".chap").open);
		// Back at the top the label is the plain word.
		await page.evaluate(() => scrollTo(0, 0)); await page.waitForTimeout(250);
		r.label0 = await page.evaluate(() => document.querySelector("[data-now]").textContent);
		r.over = await page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth);
		const ok = r.top0 === 0 && r.stuck === 0 && `${r.bar}px` === r.barVar && r.label.endsWith("The empty building") && r.current?.endsWith("The empty building") && r.open && r.listFits && r.closed && r.landed > 10 && r.landed < 50 && r.label2.endsWith("One bad year") && r.esc && r.outside && r.label0 === "Sections" && r.over === 0 && !errors.length;
		console.log(ok ? "ok  " : "FAIL", name, size, ok ? "" : JSON.stringify(r), errors.join("|"));
		await page.close();
	}
	await browser.close();
}
own.close();
