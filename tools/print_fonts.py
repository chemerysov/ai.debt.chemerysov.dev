# /// script
# requires-python = ">=3.12"
# dependencies = ["fonttools[woff]"]
# ///
# Cuts the fixed weights the printed report uses out of the site's variable fonts, into tools/fonts/. Chrome writes a
# variable font into a PDF as Type 3 drawings, which some readers show rough; a fixed one is embedded as itself.
# Run again only when the fonts or the weights change:   uv run tools/print_fonts.py
from pathlib import Path

from fontTools.ttLib import TTFont
from fontTools.varLib.instancer import instantiateVariableFont

root = Path(__file__).resolve().parent.parent
files = root / "node_modules/@fontsource-variable"
out = root / "tools/fonts"
out.mkdir(exist_ok=True)

archivo = files / "archivo/files/archivo-latin-wdth-normal.woff2"
serif = files / "source-serif-4/files/source-serif-4-latin-opsz-normal.woff2"
italic = files / "source-serif-4/files/source-serif-4-latin-opsz-italic.woff2"
cuts = [
    ("report-sans-400", archivo, {"wght": 400, "wdth": 100}),
    ("report-sans-620", archivo, {"wght": 620, "wdth": 100}),
    ("report-sans-wide-660", archivo, {"wght": 660, "wdth": 112}),
    ("report-serif-400", serif, {"wght": 400, "opsz": 11}),
    ("report-serif-650", serif, {"wght": 650, "opsz": 11}),
    ("report-serif-400-italic", italic, {"wght": 400, "opsz": 11}),
]
for name, source, axes in cuts:
    font = instantiateVariableFont(TTFont(source), axes)
    # The licence reserves the original names, so a changed copy goes by its own.
    family = name.replace("-", " ").title()
    for record in font["name"].names:
        if record.nameID in (1, 3, 4, 16, 21):
            record.string = family
        elif record.nameID in (6, 25):
            record.string = family.replace(" ", "")
        elif record.nameID in (2, 17, 22):
            record.string = "Regular"
    font.flavor = "woff2"
    font.save(out / f"{name}.woff2")
    print(name, (out / f"{name}.woff2").stat().st_size)
