# lyset

CLI that renders a print-document IR (JSON) to DOCX, PDF, and page PNGs
through [`rdocx`](https://github.com/lofcz/rdocx). Word and PDF share one
layout engine, so they look the same.

The IR is defined in `src/ir.rs`. Unknown fields are rejected. Formulas
may carry presentation MathML; otherwise the authored LaTeX is parsed by
rdocx's subset.

Arbitrary HTML/CSS is retained as an `html` block with `html`, optional `css`
and `audience`, and prepared native `fallback` blocks. CSS is never reduced to
the native prose vocabulary. An empty fallback fails native rendering instead
of dropping the authored block. Word renders the fallback, keeping surrounding
exercises editable.

Documents needing browser layout also carry
`presentation: { "kind": "html", "html": "<!DOCTYPE html>..." }`. The host
renders this self-contained, isolated HTML presentation with Chromium for
selectable PDF text, CSS layout and color emoji. The native CLI accepts this
source for DOCX, but rejects PDF/PNG requests for it so browser content cannot
silently fall back to a different native layout. The TypeScript schema and host
must be deployed alongside this sidecar capability.

`rdocx` comes from the exact Git revision pinned in `Cargo.toml`, including
editable boxed math and correct PDF text extraction after ligatures. System
fonts are disabled for deterministic output. No sibling checkout is required.

Noto Emoji is embedded for deterministic monochrome emoji fallback,
including flags and joined sequences, but only when some string in the IR
has a character the font draws. Documents without emoji do not carry the
~870 KB font (the typical export shrinks from ~600 KB to ~16 KB). The outline font works
in both PDF and DOCX without installing fonts on the server. Its SIL Open Font
License is included in `fonts/OFL-NotoEmoji.txt`. `fonts/NotoEmoji-Regular.ttf`
is the weight-400 static instance of Google Fonts' `ofl/notoemoji/NotoEmoji[wght].ttf`,
generated with fontTools `instantiateVariableFont(font, {"wght": 400})`.

Unsupported or malformed formulas are preserved as literal text and reported
in `warnings`. They do not abort the rest of the export.

The bundled Noto Sans Symbols 2 subset supplies checkmarks and other school
notation missing from the math font. It is embedded only when needed, including
symbols encoded as MathML entities. Formulas with unavailable glyphs fall back
individually with a warning, preserving the other editable equations and both
export formats. The subset recipe and licence are in `fonts/`.

```
lyset render <ir.json> --docx <out.docx> [--pdf <out.pdf>] [--png-dir <dir>] [--dpi <n>]
```

stdout is one JSON line: `{ "pages": n | null, "warnings": [...] }`.
Exit 0 success, 1 render failure, 2 usage.

```bash
cargo build --release --locked # target/release/lyset
cargo test --locked
# Windows MSVC cross-build from Linux (requires cargo-xwin):
cargo xwin build --release --locked --target x86_64-pc-windows-msvc
```

Code blocks use a `paragraph` with `style: "code"` and literal text/break
inlines. They render as shaded, regular monospace paragraphs. Four-column
tabs, indentation and empty lines are preserved. Long blocks may span pages.
Older task prompts containing code-only lines are split into code blocks
without treating inline identifiers inside prose as blocks.

GitHub Actions builds `lyset-linux-x86_64` and `lyset-windows-x86_64`
artifacts on pushes. The rdocx revision is pinned in both Cargo files.

Highlighted code tokens can set `color` to a six-digit hexadecimal foreground (with an optional `#`) and use `bold`, `italic`, `underline`, or `strike`. These runs retain their formatting through DOCX and PDF export. Producers should supply Shiki light-theme token colours for the light code panel. Plain code remains regular monospace.

## Page counts and WebAssembly

The crate is a library (`src/lib.rs`) plus the CLI. `lyset::count` lays a
document out with the same engine and bundled fonts as `lyset render`, without
writing DOCX or PDF, so its page count equals the PDF's. `Counter` keeps the
last document's layout engine for the next count, and equation preflights are
cached by equation.

`wasm/` exposes it to browsers as `count_pages(irJson) -> json`
(`{ pages, approximate, warnings }` or `{ error }`). For counting:

- a picture may be sent as `measure: { width, height }` (natural pixels) instead
  of `data`/`path`; it is laid out at that size from a shared 1×1 stand-in.
  The CLI accepts it too.
- `fontSizePercent` (integer 50–200, else 100), which the CLI rejects, is applied
  like the host scales the Word file: every `w:sz`/`w:szCs` and exact or atLeast
  line height in `word/*.xml`, then laid out again.
- a document with an HTML `presentation` is counted from its native blocks and
  reported `approximate`, because the host prints its PDF in a browser.

The WebAssembly build is lean (feature `lean-fonts`):

- fonts are layout-only copies of rdocx's bundled fonts and lyset's emoji and
  symbol fonts (`wasm/fonts`, 2.7 MB instead of 10.5 MB): every glyph is a
  two-point contour over its original bounding box, so metrics, character
  maps, OpenType layout and the glyph bounds math layout reads are unchanged.
  Liberation Serif is left out; Liberation Sans, earlier in the coverage
  fallback order, draws everything it draws except a few private-use
  characters (`src/lean_coverage.rs`).
- oxml-layout comes from rdocx branch `wasm-lean` (`../rdocx-wasm`, see the
  `[patch]` in `wasm/Cargo.toml`) with `runtime-bundled-fonts` (the counter
  registers `wasm/fonts`) and `uax14-only-line-breaks` (no ICU word models;
  they only split runs of Thai, Lao, Khmer or Myanmar letters).
- text with those private-use characters or complex-script letters is counted
  with `approximate: true`.

```bash
tools/layout-fonts.py <oxml-layout>/fonts <oxml-layout>/src/bundled_fonts.rs  # needs fontTools
tools/build-wasm.sh <dest-dir>   # wasm-pack --target web --release, plus README
```

Rerun `tools/layout-fonts.py` whenever the rdocx pin changes. `wasm/Cargo.lock`
must resolve every crate the CLI uses to the CLI's version (the script checks
this); refresh it from `Cargo.lock` after dependency changes.

## Word compatibility

`tools/word-verify/` holds the Word checks: a service that opens files in a
real, hidden Microsoft Word (normal open, Protected View with Enable Editing,
repair) and reports Word's own error text, a static linter that CI runs on
rendered samples, a fixture generator that records which defects Word
rejects, and a bisector that shrinks a failing DOCX to a minimal fragment.
See `tools/word-verify/README.md`.
