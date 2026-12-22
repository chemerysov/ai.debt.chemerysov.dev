// A printed page shows the folded tables open, and folds them again afterwards.
let opened: HTMLDetailsElement[] = [];
addEventListener("beforeprint", () => {
	opened = [...document.querySelectorAll<HTMLDetailsElement>("details.print-open:not([open])")];
	opened.forEach((d) => (d.open = true));
});
addEventListener("afterprint", () => {
	opened.forEach((d) => (d.open = false));
	opened = [];
});
