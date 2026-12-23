# ai.debt.chemerysov.dev

A valuation of thirteen loans that pay for AI data centers, presented as a website at [ai.debt.chemerysov.dev](https://ai.debt.chemerysov.dev). Built with Astro.

`model/scripts/facts.py` holds what the filings, fund files and rate tables say, with sources. `model/scripts/build_model.py` writes the workbook from it, `model/scripts/flex.py` moves the judgements, and `tools/export.py` writes `src/data/debt.json`, the figures the site shows. `pnpm build` also prints the report as a PDF and the preview image with Playwright's Chromium. The filings and fund files the figures were read from are public documents of others and are not in the repository.

## Local

```
pnpm install
pnpm exec playwright install chromium    # once, for pnpm build
pnpm dev          # http://localhost:8019
pnpm build
pnpm preview      # http://localhost:8019, when the dev server is not running
```

`./model/scripts/recalc.sh` rebuilds the workbook and has Excel for Mac calculate it. `pnpm run export` then updates the figures.

## Deploy

`./deploy.sh` has the workflow build the site and the image on GitHub, then runs the image on the server, using shared steps kept in a private repository.

## License

The code is under the MIT License. The text of the report, its figures and the workbook are © 2026 Andrii Chemerysov, all rights reserved. The fonts, and the fixed weights of them in `tools/fonts/`, are under the licenses in `public/fonts/`.
