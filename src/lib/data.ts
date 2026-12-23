// The figures, written by tools/export.py from the workbook, and how the site prints them.
import d from "../data/debt.json";

export const { notes, also, safe, igPriced, own10, credit, assumptions, weighted, mean, stress, wall, support, flex, base, allWorse, market, index, ig, backers: owing, developers, wider, fit, recoveryBonds } = d;
export type Note = (typeof notes)[number];
export type Backer = "Google" | "CoreWeave" | "Meta" | "Amazon" | "Oracle";

const minus = (s: string) => s.replace("-", "\u2212");
export const pct = (x: number, places = 1) => minus((x * 100).toFixed(places)) + "%";
// A difference between two yields, in percentage points.
export const pts = (x: number, places = 1) => minus((x * 100).toFixed(places));
export const signed = (x: number, places = 1) => (x > 0 ? "+" : "") + pts(x, places);
export const bn = (m: number, places = 1) => `$${(Math.round((m / 1000) * 10 ** places) / 10 ** places).toFixed(places)}bn`;
export const mn = (m: number) => `$${Math.round(m).toLocaleString("en-US")}m`;
export const times = (x: number, places = 1) => `${x.toFixed(places)}x`;
export const when = (iso: string, day = false) =>
	new Date(iso).toLocaleDateString("en-GB", { day: day ? "numeric" : undefined, month: day ? "long" : "short", year: "numeric", timeZone: "UTC" });
// A small count in words, for the start of a sentence.
export const word = (n: number, capital = false) => { const w = ["no", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine", "ten", "eleven", "twelve", "thirteen"][n]; return capital ? w[0].toUpperCase() + w.slice(1) : w; };
// "A, B and C".
export const list = (names: string[]) => names.join(", ").replace(/, ([^,]*)$/, " and $1");

export const by = (key: string) => {
	const n = notes.find((x) => x.key === key);
	if (!n) throw new Error(`No notes called ${key}`);
	return n;
};
export const backers: Backer[] = ["Google", "CoreWeave", "Meta", "Amazon", "Oracle"];
export const of = (b: string) => notes.filter((n) => n.behind === b).sort((a, z) => z.size - a.size);
export const inOrder = backers.flatMap(of);
export const sum = (items: Note[], f: (n: Note) => number) => items.reduce((s, n) => s + f(n), 0);
export const total = sum(notes, (n) => n.size);
export const strong = notes.filter((n) => n.behind !== "CoreWeave");
export const range = (items: Note[], f: (n: Note) => number) => [Math.min(...items.map(f)), Math.max(...items.map(f))] as const;
// Share of what is owed that comes back in one ending after a tenant failure on the stress date.
export const back = (n: Note, site: number, claim = 0) => Math.max(0, Math.min(1, (site * (1 - assumptions.cost) + claim + n.dsra) / n.owed));
export const endings = (n: Note) => ({ kept: back(n, n.siteKept), keptGlut: back(n, n.siteKeptGlut), relet: back(n, n.siteMarket, n.claim), reletGlut: back(n, n.siteGlut, n.claimGlut) });

// A sentence that depends on a figure goes through here, so the build stops when the figure no longer supports it.
export function claim(holds: boolean, sentence: string) {
	if (!holds) throw new Error(`The figures no longer support: "${sentence}"`);
	return sentence;
}
