# cdxml-to-pdfs

![Built with Claude](https://img.shields.io/badge/Built%20with-Claude%20AI-D97757?logo=claude&logoColor=white)

> This tool was written with the help of [Claude](https://claude.ai), an AI assistant made by Anthropic.

Export every structure of a ChemDraw `.cdxml` file to its own PDF, PNG, EPS
and/or SVG file, keeping grouped objects together and keeping the original look
(fonts, line widths, bond spacing, arrows).

```
python cdxml_to_pdfs.py example.cdxml -f all
```

```
4 object(s) found (fragment: 2, group: 1, reaction_group: 1)
2 free-standing (ungrouped) text/arrow/graphic object(s) skipped (use --include-loose to export them)
Format(s): pdf, png, eps, svg  (PNG: 600 dpi, transparent background)
ChemDraw COM: ChemDraw_x64.Application
  example_pdf/example_001_reaction_group.pdf  [chemdraw-pdf]
  example_png/example_001_reaction_group.png  [chemdraw-pdf+pdfium]
  example_eps/example_001_reaction_group.eps  [chemdraw-pdf+inkscape]
  example_svg/example_001_reaction_group.svg  [chemdraw-pdf+mupdf]
  ...
Done:
  4 PDF file(s) -> C:\...\example_pdf
  4 PNG file(s) -> C:\...\example_png
  4 EPS file(s) -> C:\...\example_eps
  4 SVG file(s) -> C:\...\example_svg
```

## Output formats

|`-f / --format`|Result|Folder|
|-|-|-|
|`pdf` (default)|vector PDF|`<name>_pdf/`|
|`png`|PNG, **600 dpi, transparent background** (fixed, no options)|`<name>_png/`|
|`eps`|vector EPS, text as outlines (`chemdraw` backend)|`<name>_eps/`|
|`svg`|vector SVG, transparent background, text as outlines|`<name>_svg/`|
|`all`|all four|`<name>_pdf/`, `<name>_png/`, `<name>_eps/`, `<name>_svg/`|

Every format always goes into its own folder, also with `all`. The folders are
created next to the input file, or inside the folder given with `-o`.

## How objects are split

|In ChemDraw|Result|
|-|-|
|Grouped objects (e.g. anion + counter-ion + brackets + charge)|one PDF: `*_group.pdf`|
|Grouped reaction (structures + arrow + reagent text)|one PDF: `*_reaction_group.pdf`|
|Ungrouped structure|one PDF per structure: `*_fragment.pdf`|
|Charge symbol, bracket or short charge text (`2−`, `+`) overlapping an ungrouped structure|attached to that structure (turn off with `--no-attach`)|
|Free-standing text, arrow or shape that is not grouped|skipped (export with `--include-loose`)|

Tip: if a reaction or an ion pair should end up in one PDF, select it in
ChemDraw and group it (**Object → Group**, Ctrl+G) before running the script.

## Backends

**`chemdraw` (Windows + ChemDraw, recommended).** Each object is written to a
stand-alone `.cdxml` that keeps the original font table, color table and all
document style settings. ChemDraw itself then opens it through COM automation
and saves it as PDF, so the output is exactly what ChemDraw draws. If your
ChemDraw version cannot save PDF directly, the script saves EMF and converts
it to PDF with [Inkscape](https://inkscape.org/) (if installed); the page is then
fitted to the whole drawing plus `--margin`. The size of an EMF depends on the
monitor and its Windows display scaling, so the script sends a square of known
size through the same steps in every run (`Size check: ...`) and corrects the
drawings to their real size. PDFs that
ChemDraw saves as a full page are cropped to the drawing automatically.
PNG files are made from this ChemDraw PDF (rasterised at 600 dpi with
pypdfium2 on a transparent background). EPS files are made from the
same PDF with Inkscape, with the text as outlines. ChemDraw's own EPS is only
used if Inkscape is missing, because it replaces fonts (e.g. Roboto by Times)
and loses bold and italic. SVG files are converted from the ChemDraw PDF with PyMuPDF, or
with Inkscape if PyMuPDF is not installed.

**`python` (anywhere, no ChemDraw needed).** A built-in renderer based on
pycairo. It uses the coordinates, fonts (e.g. Roboto, Arial), sizes and the
`LineWidth`, `BoldWidth`, `BondSpacing`, `MarginWidth` and `HashSpacing`
settings stored in the CDXML. Text stays real, embedded font text. The result
is very close to ChemDraw, but not pixel-identical (arrowheads, rare bond types
and some graphics are approximated).

**`auto` (default).** On Windows, ChemDraw is tried first. If ChemDraw is not
available or cannot save a piece, that piece is rendered with the python
backend. The tag at the end of each output line shows which one was used:
`[chemdraw-pdf]`, `[chemdraw-emf-inkscape]`, `[...+pdfium]` (PNG from the
ChemDraw PDF), `[...+mupdf]` / `[...+inkscape]` (SVG or EPS from the ChemDraw
PDF), `[chemdraw-eps]` (EPS saved by ChemDraw itself) or `[python]`.

## Installation

Python 3.8+ (tested with Anaconda Python 3.13 on Windows 11).

```
pip install -r requirements.txt
```

|Package|Needed for|
|-|-|
|`pywin32`|`chemdraw` backend (Windows only)|
|`pypdf`, `pypdfium2`, `pillow`|cropping the PDFs saved by ChemDraw, correcting their size; PNG output of the `chemdraw` backend|
|`pymupdf`|SVG output of the `chemdraw` backend (AGPL-3.0 licensed; not needed if Inkscape is installed)|
|`pycairo`|`python` backend (PDF, PNG, EPS and SVG)|
|[Inkscape](https://inkscape.org/)|`chemdraw` backend: EPS output, and PDF output if ChemDraw cannot save PDF itself; SVG without PyMuPDF|

Check that everything is found:

```
python cdxml_to_pdfs.py --diag
```

## Usage

```
python cdxml_to_pdfs.py drawing.cdxml                          # PDF -> drawing_pdf\
python cdxml_to_pdfs.py drawing.cdxml -f png                   # PNG -> drawing_png\
python cdxml_to_pdfs.py drawing.cdxml -f svg                   # SVG -> drawing_svg\
python cdxml_to_pdfs.py drawing.cdxml -f all                   # drawing_pdf\, drawing_png\, drawing_eps\, drawing_svg\
python cdxml_to_pdfs.py drawing.cdxml -f eps -o out --backend chemdraw   # out\drawing_eps\
python cdxml_to_pdfs.py drawing.cdxml --backend python --include-loose
python cdxml_to_pdfs.py drawing.cdxml --keep-cdxml             # also keep the per-object .cdxml files
```

|Option|Description|
|-|-|
|`-f, --format`|`pdf` (default), `png` (600 dpi, transparent), `eps`, `svg` or `all`|
|`-o, --outdir DIR`|folder in which the `<file name>_pdf` / `_png` / `_eps` / `_svg` folders are created (default: the folder of the input)|
|`--backend`|`auto` (default), `chemdraw` or `python`|
|`--include-loose`|also export ungrouped free-standing texts / arrows / shapes|
|`--no-attach`|do not attach charge symbols / brackets to structures automatically|
|`--keep-cdxml`|keep the per-object `.cdxml` files in `<file name>_cdxml` (they open in ChemDraw unchanged)|
|`--margin PT`|margin around the drawing in points (default 2)|
|`--no-crop`|do not crop the PDFs saved by ChemDraw|
|`--progid ID`|ChemDraw COM ProgID to use (see `--diag`)|
|`--diag`|check the environment and exit|

Output files are named `<input>_<number>_<kind>.<format>`, numbered in document
order. An example drawing (`example.cdxml`) and the PDFs made from it (`example_pdf/`)
are included in the repository.

## Troubleshooting

**`pycairo cannot be loaded: ImportError: DLL load failed while importing _cairo`**
The pycairo installed in Anaconda is missing its cairo DLL. Reinstall the pip
wheel (it bundles the DLL):

```
pip install --force-reinstall --no-cache-dir pycairo
```

or `conda install -c conda-forge pycairo cairo`.

**`ChemDraw not available (... Invalid class string ...)`**
ChemDraw's COM object is registered under a different name. Run `--diag`: it
lists the ChemDraw ProgIDs found in the registry (e.g.
`ChemDraw_x64.Application` for Revvity ChemDraw). The script picks them up
automatically; you can also force one with `--progid`.

**`ChemDraw could not save it as PDF` / `as EPS`**
The exact error from ChemDraw / Inkscape is printed under this line. With
`--backend auto` the piece is then rendered with the python backend instead.

## Limitations

* The `chemdraw` backend needs Windows with ChemDraw installed.
* Fonts used in the drawing must be installed on the machine (for both
backends); a missing font is silently substituted.
* EPS has no transparency.
* In drawings that go through EMF, Windows rounds the font size to whole screen
pixels, so the letters can be a few percent larger or smaller than in ChemDraw
(e.g. 10.2 pt instead of 10 pt).
* Text in the SVG and EPS files is stored as outlines: it looks the same on every
machine, but it cannot be edited as text.
* The `python` backend does not draw orbitals, embedded objects (images, OLE)
or TLC plates; of the attachment points, only the wavy line is drawn.

## Acknowledgements

This tool was written with the help of [Claude](https://claude.ai), an AI assistant made by Anthropic.

