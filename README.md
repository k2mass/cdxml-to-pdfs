# cdxml-to-pdfs

Export every structure of a ChemDraw `.cdxml` file to its own PDF, keeping
grouped objects together and keeping the original look (fonts, line widths,
bond spacing, arrows).

```
python cdxml_to_pdfs.py drawing.cdxml
```

```
4 object(s) found (fragment: 2, group: 1, reaction_group: 1)
1 free-standing (ungrouped) text/arrow/graphic object(s) skipped (use --include-loose to export them)
ChemDraw COM: ChemDraw_x64.Application
  drawing_001_fragment.pdf  [chemdraw-pdf]
  drawing_002_group.pdf  [chemdraw-pdf]
  drawing_003_reaction_group.pdf  [chemdraw-pdf]
  drawing_004_fragment.pdf  [chemdraw-pdf]
Done: 4 PDF(s) -> C:\...\drawing_pdf
```

## How objects are split

| In ChemDraw                                                        | Result                                        |
|--------------------------------------------------------------------|-----------------------------------------------|
| Grouped objects (e.g. anion + counter-ion + brackets + charge)     | one PDF: `*_group.pdf`                        |
| Grouped reaction (structures + arrow + reagent text)               | one PDF: `*_reaction_group.pdf`               |
| Ungrouped structure                                                | one PDF per structure: `*_fragment.pdf`       |
| Charge symbol, bracket or short charge text (`2−`, `+`) overlapping an ungrouped structure | attached to that structure (turn off with `--no-attach`) |
| Free-standing text, arrow or shape that is not grouped             | skipped (export with `--include-loose`)       |

Tip: if a reaction or an ion pair should end up in one PDF, select it in
ChemDraw and group it (**Object → Group**, Ctrl+G) before running the script.

## Backends

**`chemdraw` (Windows + ChemDraw, recommended).** Each object is written to a
stand-alone `.cdxml` that keeps the original font table, color table and all
document style settings. ChemDraw itself then opens it through COM automation
and saves it as PDF, so the output is exactly what ChemDraw draws. If your
ChemDraw version cannot save PDF directly, the script saves EMF and converts
it to PDF with [Inkscape](https://inkscape.org/) (if installed). PDFs that
ChemDraw saves as a full page are cropped to the drawing automatically.

**`python` (anywhere, no ChemDraw needed).** A built-in renderer based on
pycairo. It uses the coordinates, fonts (e.g. Roboto, Arial), sizes and the
`LineWidth`, `BoldWidth`, `BondSpacing`, `MarginWidth` and `HashSpacing`
settings stored in the CDXML. Text stays real, embedded font text. The result
is very close to ChemDraw, but not pixel-identical (arrowheads, rare bond types
and some graphics are approximated).

**`auto` (default).** On Windows, ChemDraw is tried first. If ChemDraw is not
available or cannot save a piece, that piece is rendered with the python
backend. The tag at the end of each output line shows which one was used:
`[chemdraw-pdf]`, `[chemdraw-emf-inkscape]` or `[python]`.

## Installation

Python 3.8+ (tested with Anaconda Python 3.13 on Windows 11).

```
pip install -r requirements.txt
```

| Package               | Needed for                                     |
|-----------------------|------------------------------------------------|
| `pywin32`             | `chemdraw` backend (Windows only)              |
| `pypdf`, `pypdfium2`, `pillow` | cropping the PDFs saved by ChemDraw   |
| `pycairo`             | `python` backend                               |
| Inkscape (optional)   | EMF → PDF fallback of the `chemdraw` backend   |

Check that everything is found:

```
python cdxml_to_pdfs.py --diag
```

## Usage

```
python cdxml_to_pdfs.py drawing.cdxml                          # auto backend, output in drawing_pdf\
python cdxml_to_pdfs.py drawing.cdxml -o out --backend chemdraw
python cdxml_to_pdfs.py drawing.cdxml --backend python --include-loose
python cdxml_to_pdfs.py drawing.cdxml --keep-cdxml             # also keep the per-object .cdxml files
```

| Option              | Description                                                              |
|---------------------|--------------------------------------------------------------------------|
| `-o, --outdir DIR`  | output folder (default: `<file name>_pdf` next to the input)             |
| `--backend`         | `auto` (default), `chemdraw` or `python`                                 |
| `--include-loose`   | also export ungrouped free-standing texts / arrows / shapes              |
| `--no-attach`       | do not attach charge symbols / brackets to structures automatically      |
| `--keep-cdxml`      | keep the per-object `.cdxml` files (they open in ChemDraw unchanged)     |
| `--margin PT`       | margin around the drawing in points (default 2)                          |
| `--no-crop`         | do not crop the PDFs saved by ChemDraw                                   |
| `--progid ID`       | ChemDraw COM ProgID to use (see `--diag`)                                |
| `--diag`            | check the environment and exit                                           |

Output files are named `<input>_<number>_<kind>.pdf`, numbered in document
order. An example drawing is in [`examples/example.cdxml`](examples/example.cdxml).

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

**`ChemDraw could not save it as PDF`**
The exact error from ChemDraw / Inkscape is printed under this line. With
`--backend auto` the piece is then rendered with the python backend instead.

## Limitations

- The `chemdraw` backend needs Windows with ChemDraw installed.
- Fonts used in the drawing must be installed on the machine (for both
  backends); a missing font is silently substituted.
- The `python` backend does not draw orbitals, embedded objects (images, OLE)
  or TLC plates.
