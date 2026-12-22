// "If one company stopped paying": redraws the losses for the company and the market chosen.
const money = (m: number) => (m < 0.5 ? "none" : `$${Math.round(m).toLocaleString("en-US")}m`);

for (const box of document.querySelectorAll<HTMLElement>("[data-failure]")) {
	const form = box.querySelector("form");
	if (!form) continue;
	const cost = Number(box.dataset.cost);
	const full = Number(box.dataset.full);
	const rows = [...box.querySelectorAll<HTMLElement>("[data-behind]")];
	const redraw = () => {
		const choice = new FormData(form);
		const site = choice.get("market") === "glut" ? "glut" : "market";
		let lost = 0;
		let owed = 0;
		for (const row of rows) {
			const debt = Number(row.dataset.owed);
			const hit = row.dataset.behind === choice.get("company");
			const back = Number(row.dataset[site]) * (1 - cost) + Number(row.dataset.reserve);
			const loss = hit ? Math.max(0, debt - back) : 0;
			owed += hit ? debt : 0;
			lost += loss;
			row.classList.toggle("is-hit", hit);
			row.querySelector(".loss")?.setAttribute("width", `${(loss / full) * 100}%`);
			const said = row.querySelector(".figure");
			if (said) said.textContent = hit ? money(loss) : "pays";
		}
		const total = box.querySelector("output");
		if (total) total.textContent = `${lost < 0.5 ? "No loss" : `${lost < 100 ? money(lost) : `$${(lost / 1000).toFixed(1)}bn`} lost`} on $${(owed / 1000).toFixed(1)}bn owed`;
	};
	form.addEventListener("change", redraw);
	redraw();
}
