// The site's pages in the order of the menu, which the phone menu, the sitemap and the 404 list in full.
export type Page = { href: string; title: string; summary: string; strip: boolean };

export const pages: Page[] = [
	{ href: "/", title: "Summary", summary: "What the loans pay, and what for.", strip: true },
	{ href: "/report/", title: "Full report", summary: "The questions that decide the result, then eleven sections from how the loans work to what the valuation leaves out.", strip: true },
	{ href: "/loans/", title: "The loans", summary: "Terms, site, tenant and result for each of the thirteen.", strip: true },
	{ href: "/download/", title: "Download", summary: "The report as a PDF, the workbook, and the sources.", strip: true },
	{ href: "/about/", title: "About", summary: "The author and this site.", strip: true },
	{ href: "/disclosures/", title: "Disclosures", summary: "What this valuation is, and is not.", strip: false },
];
