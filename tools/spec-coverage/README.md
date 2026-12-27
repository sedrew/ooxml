# spec-coverage

Measures how much of the OOXML schemas a library mentions in its source, and writes an HTML
report: coverage by area and Office version, by namespace, and element by element.

It reads source with tree-sitter, so every language is handled the same way. Supported today:
TypeScript and JavaScript, Python, Rust. Adding a language is one entry in `LANGUAGES`
(`spec_coverage/scan.py`): its extensions, its grammar package and two queries.

```bash
uv sync
uv run python -m spec_coverage report            # uses spec-coverage.toml (ooxml-core)
uv run python -m spec_coverage report --config path/to/other.toml --out path/to/out
uv run --group dev pytest
```

The report is `out/index.html` (one self-contained file) next to `out/coverage.json`.
`--min 50` makes the command fail when element coverage is below that percentage.

## Any library, and comparing two

The tool is not tied to this repository. Point it at the source of any library; without a config
the generic defaults apply (common file naming for readers, writers and builders, every area in
every path):

```bash
uv run python -m spec_coverage report --root ~/src/python-docx/src --name python-docx --out out/python-docx
uv run python -m spec_coverage report --root ~/src/docx-rs/src --name docx-rs --out out/docx-rs
uv run python -m spec_coverage compare out/python-docx/coverage.json out/docx-rs/coverage.json
```

`compare` takes two `coverage.json` files (two libraries, two branches, two releases) and writes
`out/compare/index.html`: the totals of both with their difference, coverage by area and Office
version side by side, and every element that differs. A config of its own (`--config`) makes a
library's numbers more exact: which files read, write and create, and which folders own an area.

Both pages have format tabs: all formats, PowerPoint, Word, Excel. A tab keeps the areas that
format uses: its own markup (PresentationML for PowerPoint) plus the ones every format shares
(DrawingML, charts, SmartArt, maths, VML). An area's formats can be set in the config
(`formats = ["pptx"]` on an `[[area]]`).

## Checking against real documents

`needs` reads `.pptx`, `.docx` and `.xlsx` files (or folders of them) and looks up every element,
attribute and enumeration value they contain in a coverage run. The document side is exact: names
are taken by namespace URI from the XML itself.

```bash
uv run python -m spec_coverage needs out/coverage.json path/to/decks --out out/needs
```

It answers "does this library know everything my files contain?" and lists what it does not
mention. Run on documents a library is known to write, it also measures the scan itself: whatever
is reported missing there is a miss of the tool, not of the library.

## What the number means

An element counts as covered when its name occurs in a string literal of the scanned source:
with its prefix (`'cx:numDim'`, `<cx:numDim>`) anywhere, or without one (`'numDim'`) inside the
folders of its own area. Comments, documentation strings and excluded files (tests) never count.

This is "mentioned in the code". It is not evidence that the element is read correctly, written
correctly or behaves as in Office. Known limits:

- A bare name only counts for a namespace the project shows it handles (it spells the namespace
  URI or uses its prefix somewhere), so a presentation library is not credited with Word elements.
- A name written as markup in a string (`<a:r>`) counts as writing, whatever its file is called.
- An attribute key marked by an XML mapper (`@_val`, `@val`, `$val`) is read as the attribute.
- An attribute whose name few elements declare counts when any file of the project mentions it,
  so a shared helper that writes the attributes of several elements is not missed.
- A bare name cannot say which namespace is meant. Names of one or two characters, and names that
  several namespaces of one area declare, are flagged as inexact in the report.
- Read and write are decided by file path patterns in the config (`[roles]`), not by analysis.
  A file matching neither only yields the status "seen".
- An attribute counts when its name occurs in the same file as its element, as a literal or as a
  field name (`{ val: 1 }`). An enum value counts when it is a literal in a file that mentions the
  element or names a field after it. Common words (`auto`, `ctr`) still match by accident.
- "The API creates it" means a file of the `create` role works on the element. It separates
  building new content from loading and saving existing content; it does not prove the output.
- "Kept verbatim" cannot be detected; list such elements under `[kept]` in the config.
- Names built at run time or stored in constants are not resolved.

## Layout

- `spec_coverage/`: `inventory.py` (the schemas), `scan.py` (tree-sitter), `match.py` (statuses),
  `report.py` and `report.html` (the page), `fetch.py` (schema download), `cli.py`.
- `specs/open-xml-sdk/`: the schema data, pinned (see its README).
- `spec-coverage.toml`: the configuration for `src/core`.
