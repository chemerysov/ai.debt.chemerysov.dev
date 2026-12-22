// The figures, written by tools/export.py from the workbook, and how the site prints them.
import d from "../data/debt.json";

export const { notes, credit, assumptions, mean, stress, wall, support, flex, base, allWorse, market, index, also } = d;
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

export const by = (key: string) => {
	const n = notes.find((x) => x.key === key);
	if (!n) throw new Error(`No notes called ${key}`);
	return n;
};
export const backers: Backer[] = ["Google", "CoreWeave", "Meta", "Amazon", "Oracle"];
export const of = (b: string) => notes.filter((n) => n.behind === b).sort((a, z) => z.size - a.size);
export const inOrder = backers.flatMap(of);
export const sum = (list: Note[], f: (n: Note) => number) => list.reduce((s, n) => s + f(n), 0);
export const total = sum(notes, (n) => n.size);
export const strong = notes.filter((n) => n.behind !== "CoreWeave");
export const range = (list: Note[], f: (n: Note) => number) => [Math.min(...list.map(f)), Math.max(...list.map(f))] as const;

// A sentence that depends on a figure goes through here, so the build stops when the figure no longer supports it.
export function claim(holds: boolean, sentence: string) {
	if (!holds) throw new Error(`The figures no longer support: "${sentence}"`);
	return sentence;
}
