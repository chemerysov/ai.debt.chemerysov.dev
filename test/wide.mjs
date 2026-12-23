// Whatever is wider than the printed page: Chrome shrinks a whole document until its widest element fits, so one wide
// table makes all the type smaller. The page is A4 less its margins, 672 px.   node test/wide.mjs [path]
import { chromium } from "playwright";
import { serve } from "../tools/serve.mjs";

const path = process.argv[2] ?? "/report/";
const own = await serve("dist");
const browser = await chromium.launch();
const width = Math.floor(((210 - 32) / 25.4) * 96);
const page = await browser.newPage({ viewport: { width, height: 1000 } });
await page.goto(own.url + path, { waitUntil: "networkidle" });
await page.emulateMedia({ media: "print" });
const found = await page.evaluate((width) => {
	const out = [];
	for (const el of document.querySelectorAll("main *")) {
		const r = el.getBoundingClientRect();
		if (r.width && r.right > width + 1 && !el.closest("svg svg, .defs")) out.push(`${el.tagName.toLowerCase()}.${el.getAttribute("class") ?? ""} to ${Math.round(r.right)}: ${el.textContent.trim().slice(0, 50)}`);
	}
	return { scroll: document.documentElement.scrollWidth, out };
}, width);
console.log(`page ${width} px, content ${found.scroll} px, ${found.out.length} elements past the edge`);
for (const line of found.out.slice(0, 30)) console.log("  " + line);
await browser.close();
own.close();
process.exitCode = found.out.length ? 1 : 0;
