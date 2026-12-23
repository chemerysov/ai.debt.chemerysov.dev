// "If one company stopped paying": redraws the losses for the company and the ending chosen.
const money = (m: number) => (m < 0.5 ? "none" : `$${Math.round(m).toLocaleString("en-US")}m`);

for (const box of document.querySelectorAll<HTMLElement>("[data-failure]")) {
	const form = box.querySelector("form");
	if (!form) continue;
	const full = Number(box.dataset.full);
	const rows = [...box.querySelectorAll<HTMLElement>("[data-behind]")];
	const redraw = () => {
		const choice = new FormData(form);
		const ending = choice.get("market") === "mix" ? "mix" : "harsh";
		let lost = 0;
		let owed = 0;
		for (const row of rows) {
			const debt = Number(row.dataset.owed);
			const hit = row.dataset.behind === choice.get("company");
			const loss = hit ? debt * (1 - Number(row.dataset[ending])) : 0;
			owed += hit ? debt : 0;
			lost += loss;
			row.classList.toggle("is-hit", hit);
			row.querySelector(".loss")?.setAttribute("width", `${(loss / full) * 100}%`);
			const said = row.querySelector(".figure");
			if (said) said.textContent = hit ? money(loss) : "pays";
		}
		// The printed page has no buttons to show the choice, so it is written out.
		const chosen = box.querySelector("[data-case]");
		if (chosen) chosen.textContent = `${choice.get("company")} stops paying, and ${ending === "mix" ? "its sites end in the mix of endings" : "every site is re-let in a glut"}: `;
		const total = box.querySelector("output");
		if (total) total.textContent = `${lost < 0.5 ? "No loss" : `${lost < 100 ? money(lost) : `$${(lost / 1000).toFixed(1)}bn`} lost`} on $${(owed / 1000).toFixed(1)}bn owed`;
	};
	form.addEventListener("change", redraw);
	redraw();
}
