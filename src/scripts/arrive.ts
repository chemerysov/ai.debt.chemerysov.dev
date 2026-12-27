// The page shows once its own fonts are here, so it opens in its final shape.
// The styles show it by themselves after a while, whatever becomes of this.
// Laid out first, so that the fonts the page uses are being asked for.
void document.body.offsetHeight;
void document.fonts.ready.then(() => document.documentElement.classList.add("has-arrived"));
