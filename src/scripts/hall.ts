// The data hall: a card naming the loan under the pointer or the keyboard focus.
for (const hall of document.querySelectorAll<HTMLElement>("[data-hall]")) {
	const card = hall.querySelector<HTMLElement>(".hall-card");
	if (!card) continue;
	const lines = [...card.children] as HTMLElement[];
	const show = (cab: SVGAElement) => {
		const d = cab.dataset;
		[d.name, d.what, d.rent, d.where, d.nums].forEach((text, i) => (lines[i].textContent = text ?? ""));
		card.hidden = false;
		// Beside the cabinet, on the side with room, so the cabinet itself stays in view.
		const box = hall.getBoundingClientRect();
		const at = (cab.querySelector(".front") ?? cab).getBoundingClientRect();
		const right = at.right - box.left + 26;
		const left = right + card.offsetWidth <= box.width ? right : at.left - box.left - card.offsetWidth - 12;
		card.style.setProperty("left", `${Math.max(0, left)}px`);
		card.style.setProperty("top", `${Math.max(0, at.top - box.top)}px`);
	};
	for (const cab of hall.querySelectorAll<SVGAElement>(".cab")) {
		cab.addEventListener("pointerenter", (e) => e.pointerType !== "touch" && show(cab));
		cab.addEventListener("focus", () => show(cab));
		cab.addEventListener("pointerleave", () => (card.hidden = true));
		cab.addEventListener("blur", () => (card.hidden = true));
	}
}
