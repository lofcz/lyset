#!/usr/bin/env python3
"""Layout-only fonts and coverage tables for the WebAssembly page counter.

    tools/layout-fonts.py <oxml-layout fonts dir> <bundled_fonts.rs>

Page counting needs a font's metrics, character map and OpenType layout
tables, never its outlines. Each kept font is rewritten with every glyph
replaced by a two-point contour spanning the original bounding box, so
advances, kerning, shaping and glyph bounds (used by math layout) stay
byte-for-byte the same while the outline data goes. Hinting tables and
glyph names are dropped. Variable fonts keep their phantom-point deltas
(advance variation); point deltas of the stand-in contours are zero.

Liberation Serif is left out: in rdocx's coverage-fallback order it comes
after Liberation Sans, which draws every character it draws except a few
private-use ones, so it can never win a fallback unless the text has one of
those. src/lean_coverage.rs lists them; the counter reports text containing
them as approximate. Every other bundled font is kept (layout-only), so the
fallback choices themselves are unchanged.

Writes wasm/fonts/*.ttf, wasm/src/fonts.rs and src/lean_coverage.rs.
Needs fontTools (pip install fonttools).
"""
import os
import re
import sys

from fontTools.ttLib import TTFont
from fontTools.ttLib.tables._g_l_y_f import Glyph, GlyphCoordinates
from fontTools.ttLib.tables.ttProgram import Program

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_FONTS = os.path.join(ROOT, "wasm", "fonts")

# Later fonts in fallback order left out because an earlier kept font of the
# same style (the value) draws almost all of the same characters. Only the
# characters the earlier font lacks are risky.
DOMINATED = {
    f"LiberationSerif-{style}.ttf": f"LiberationSans-{style}.ttf"
    for style in ("Regular", "Bold", "Italic", "BoldItalic")
}
DROP_TABLES = ["DSIG", "fpgm", "prep", "cvt ", "gasp", "hdmx", "LTSH", "VDMX"]


def bundled_inventory(rs_path):
    source = open(rs_path, encoding="utf-8").read()
    # The native registry embeds deflated copies. Layout needs the original
    # TTFs in precisely the same fallback order.
    table = re.search(r"static BUNDLED_ASSETS: \[BundledAsset; (\d+)\] = \[\n(.*?)\n\];", source, re.S)
    if not table:
        raise ValueError("Missing native bundled font inventory")
    faces = re.findall(
        r'family: "([^"]+)",\s*encoded: include_bytes!\("\.\./fonts/([^"]+\.ttf)\.zlib"\)',
        table[2],
    )
    if len(faces) != int(table[1]):
        raise ValueError("Incomplete native bundled font inventory")
    return faces


def no_program():
    program = Program()
    program.fromBytecode(b"")
    return program


def layout_only(src, dst):
    font = TTFont(src)
    for tag in DROP_TABLES:
        if tag in font:
            del font[tag]
    if "post" in font:
        font["post"].formatType = 3.0
        font["post"].extraNames = []
        font["post"].mapping = {}
    if "glyf" not in font:
        raise SystemExit(f"{src}: no glyf table")
    glyf = font["glyf"]
    gvar = font["gvar"] if "gvar" in font else None
    # Deltas decode against the original point counts: read them all first.
    deltas = {}
    if gvar is not None:
        deltas = {name: list(gvar.variations.get(name, [])) for name in font.getGlyphOrder()}
    for name in font.getGlyphOrder():
        glyph = glyf[name]
        if glyph.numberOfContours == 0:
            continue
        glyph.recalcBounds(glyf)
        box = (glyph.xMin, glyph.yMin, glyph.xMax, glyph.yMax)
        stand_in = Glyph()
        stand_in.numberOfContours = 1
        stand_in.coordinates = GlyphCoordinates([(box[0], box[1]), (box[2], box[3])])
        stand_in.endPtsOfContours = [1]
        stand_in.flags = bytearray([1, 1])
        stand_in.program = no_program()
        glyf[name] = stand_in
        for variation in deltas.get(name, []):
            phantom = variation.coordinates[-4:]
            variation.coordinates = [(0, 0), (0, 0)] + list(phantom)
    if gvar is not None:
        gvar.variations = deltas
    font.save(dst)


def cmap(path):
    return set(TTFont(path, lazy=True).getBestCmap() or {})


def ranges(chars):
    out = []
    for c in sorted(chars):
        if out and out[-1][1] == c - 1:
            out[-1][1] = c
        else:
            out.append([c, c])
    return out


def rust_ranges(name, chars, doc):
    rows = ",\n".join(f"    (0x{a:04X}, 0x{b:04X})" for a, b in ranges(chars))
    return f"/// {doc}\npub(crate) const {name}: &[(u32, u32)] = &[\n{rows},\n];\n"


def main():
    fonts_dir, rs_path = sys.argv[1], sys.argv[2]
    inventory = bundled_inventory(rs_path)
    kept = [(family, f) for family, f in inventory if f not in DOMINATED]
    order = [f for _, f in inventory]
    for late, early in DOMINATED.items():
        assert order.index(early) < order.index(late), (early, late)
    os.makedirs(OUT_FONTS, exist_ok=True)
    for stale in os.listdir(OUT_FONTS):
        if stale.endswith(".ttf"):
            os.remove(os.path.join(OUT_FONTS, stale))
    for _, f in kept:
        layout_only(os.path.join(fonts_dir, f), os.path.join(OUT_FONTS, f))
    lyset_fonts = ["NotoEmoji-Regular.ttf", "NotoSansSymbols2-subset.ttf"]
    for f in lyset_fonts:
        layout_only(os.path.join(ROOT, "fonts", f), os.path.join(OUT_FONTS, f))

    entries = "\n".join(
        f'    ("{family}", include_bytes!("../fonts/{f}")),' for family, f in kept
    )
    with open(os.path.join(ROOT, "wasm", "src", "fonts.rs"), "w", encoding="utf-8") as out:
        out.write(
            "// Generated by tools/layout-fonts.py. Do not edit.\n"
            "//! rdocx's bundled inventory in its own order, layout-only, without\n"
            "//! the fonts tools/layout-fonts.py drops.\n\n"
            f"pub const BUNDLED: &[(&str, &[u8])] = &[\n{entries}\n];\n"
        )

    # A dominated font can only win a coverage fallback (at any nesting
    # level, whatever the primary font) for a character its dominator lacks.
    risky = set()
    for late, early in DOMINATED.items():
        risky |= cmap(os.path.join(fonts_dir, late)) - cmap(os.path.join(fonts_dir, early))
    with open(os.path.join(ROOT, "src", "lean_coverage.rs"), "w", encoding="utf-8") as out:
        out.write(
            "// Generated by tools/layout-fonts.py. Do not edit.\n"
            "//! Characters only a font the WebAssembly counter leaves out could draw\n"
            f"//! in a coverage fallback ({', '.join(sorted(DOMINATED))}).\n\n"
            + rust_ranges("RISKY", risky, "Text with any of these is counted as approximate.")
        )
    total = sum(os.path.getsize(os.path.join(OUT_FONTS, f)) for f in os.listdir(OUT_FONTS))
    print(f"{len(kept)} bundled + {len(lyset_fonts)} lyset fonts, {total} bytes; "
          f"risky: {len(risky)}")


if __name__ == "__main__":
    main()
