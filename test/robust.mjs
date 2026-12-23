// What a first visit can go through, on the build: scripts off, a stylesheet
// or script that fails once, scripts that come late; then the menu, the links
// of the hall and the choices of "if one company stopped paying".
//   node test/robust.mjs
import { chromium, firefox, webkit } from "playwright";
import { serve } from "../tools/serve.mjs";

const site = await serve();
const phone = { viewport: { width: 390, height: 844 } };
let failed = 0;
const say = (name, ok, more = "") => {
	if (!ok) failed++;
	console.log(`${ok ? "ok  " : "FAIL"} ${name}${more ? `: ${more}` : ""}`);
};
const dollars = (t) => { const [, n, unit] = t.match(/^\$([\d.]+)(m|bn) lost/) ?? [0, 0, "m"]; return n * (unit === "bn" ? 1000 : 1); };
const styled = (page) => page.evaluate(() => getComputedStyle(document.querySelector("h1")).fontFamily.includes("Archivo"));

async function engine(name, type) {
	const browser = await type.launch();
	const open = async (options = {}, route) => {
		const context = await browser.newContext(options);
		const page = await context.newPage();
		if (route) await route(page);
		return page;
	};

	const bare = await open({ ...phone, javaScriptEnabled: false });
	await bare.goto(site.url + "/report/");
	say(`${name}, scripts off: losses shown`, (await bare.locator(".failure output").innerText()).includes("lost on"));
	say(`${name}, scripts off: drawer closed`, !(await bare.locator("#menu").isVisible()));

	for (const kind of ["stylesheet", "script"]) {
		let dropped = 0;
		const page = await open({}, (p) =>
			p.route("**/_astro/**", (r) => (r.request().resourceType() === kind && !r.request().url().includes("try=") ? (dropped++, r.abort()) : r.continue())),
		);
		await page.goto(site.url + "/report/");
		await page.waitForTimeout(2500);
		const works = kind === "stylesheet" ? await styled(page) : await page.locator('input[value="Meta"]').check({ force: true }).then(() => page.locator(".failure output").innerText()).then((t) => t.startsWith("$") && !t.includes("$10.6bn"));
		say(`${name}, each ${kind} failing once`, dropped > 0 && works, `${dropped} dropped`);
	}

	const page = await open(phone);
	const errors = [];
	page.on("pageerror", (e) => errors.push(String(e)));
	await page.goto(site.url + "/");
	await page.locator(".menu-button").click();
	say(`${name}, menu opens over the page`, await page.locator("#menu").evaluate((m) => m.getBoundingClientRect().height >= innerHeight && getComputedStyle(m).backgroundColor === "rgb(14, 18, 21)"));
	await page.locator("#menu a", { hasText: "Full report" }).click();
	await page.waitForURL("**/report/");
	const said = {};
	for (const market of ["harsh", "mix"])
		for (const company of ["Google", "CoreWeave", "Meta", "Amazon", "Oracle"]) {
			await page.locator(`input[value="${market}"]`).check({ force: true });
			await page.locator(`input[value="${company}"]`).check({ force: true });
			said[`${company}, ${market}`] = await page.locator(".failure output").innerText();
		}
	say(`${name}, re-letting in a glut costs at least as much as the mix of endings`, Object.keys(said).filter((k) => k.endsWith("harsh")).every((k) => dollars(said[k]) >= dollars(said[k.replace("harsh", "mix")])), JSON.stringify(said));
	await page.goto(site.url + "/");
	await page.locator(".hall-narrow .cab").first().click();
	say(`${name}, a cabinet leads to its loan`, page.url().endsWith("/loans/#raylan"));
	say(`${name}, no errors`, errors.length === 0, errors.join(" | "));
	await browser.close();
}

await Promise.all([engine("Chromium", chromium), engine("WebKit", webkit), engine("Firefox", firefox)]);
site.close();
process.exit(failed ? 1 : 0);
