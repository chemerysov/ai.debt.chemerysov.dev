// The menu of a long page's sections, in the header: it names the section being read, marks it in the list and
// closes after a choice. Without this script it is still a list that opens and whose links work.
const menu = document.querySelector<HTMLDetailsElement>("[data-chapters]");
if (menu) {
	const now = menu.querySelector<HTMLElement>("[data-now]")!;
	const word = now.textContent;
	const links = [...menu.querySelectorAll<HTMLAnchorElement>("a")];
	const heads = links.map((a) => document.querySelector(`${a.hash} h2`));
	const header = menu.closest("header")!;
	let current = -2;
	const mark = () => {
		// The last section whose heading has reached the header.
		const line = header.getBoundingClientRect().bottom + 44;
		let at = -1;
		heads.forEach((h, i) => {
			if (h && h.getBoundingClientRect().top <= line) at = i;
		});
		if (at === current) return;
		current = at;
		links.forEach((a, i) => (i === at ? a.setAttribute("aria-current", "true") : a.removeAttribute("aria-current")));
		now.textContent = at < 0 ? word : (links[at].dataset.label ?? word);
	};
	let queued = false;
	addEventListener(
		"scroll",
		() => {
			if (queued) return;
			queued = true;
			requestAnimationFrame(() => {
				queued = false;
				mark();
			});
		},
		{ passive: true },
	);
	addEventListener("resize", mark);
	mark();
	menu.addEventListener("click", (e) => {
		if ((e.target as Element).closest("a")) menu.open = false;
	});
	document.addEventListener("click", (e) => {
		if (menu.open && !menu.contains(e.target as Node)) menu.open = false;
	});
	document.addEventListener("keydown", (e) => {
		if (e.key !== "Escape" || !menu.open) return;
		menu.open = false;
		menu.querySelector("summary")?.focus();
	});
}
