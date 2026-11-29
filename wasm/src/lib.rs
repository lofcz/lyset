//! Browser page counter: the lyset layout engine without DOCX or PDF output.
//!
//! `count_pages(irJson)` returns `{"pages", "approximate", "warnings"}` or
//! `{"error"}`, both as JSON strings. Pictures may be sent as
//! `{"measure": {"width", "height"}, "mime", ...}` (pixels) instead of bytes.
//! A panic aborts and traps; prefer a new instance after a trap.
//!
//! Fonts are layout-only copies of the CLI's (tools/layout-fonts.py) without
//! Liberation Serif, and line breaking skips the ICU word models. Text either
//! could affect (a few private-use characters, Thai/Lao/Khmer/Myanmar) is
//! counted with `approximate: true`.

mod fonts;

use std::cell::Cell;

use lyset::count::Counter;
use wasm_bindgen::prelude::*;

thread_local! {
    /// Taken for the duration of a call, so a call that trapped leaves no
    /// counter behind and the next call starts a fresh one.
    static COUNTER: Cell<Option<Counter>> = const { Cell::new(None) };
}

#[wasm_bindgen]
pub fn count_pages(ir_json: &str) -> String {
    // Refused after the first call, which is fine: the inventory is fixed.
    oxml_layout::bundled_fonts::set_bundled_font_data(fonts::BUNDLED.to_vec());
    let mut counter = COUNTER.with(Cell::take).unwrap_or_default();
    let out = counter.count_json(ir_json);
    COUNTER.with(|cell| cell.set(Some(counter)));
    out
}

#[cfg(test)]
mod tests {
    use super::count_pages;

    fn count(ir: serde_json::Value) -> serde_json::Value {
        serde_json::from_str(&count_pages(&ir.to_string())).unwrap()
    }
    fn text(s: &str) -> serde_json::Value {
        serde_json::json!({"version":1,"locale":"cs","kind":"worksheet","title":"T",
            "blocks":[{"kind":"paragraph","content":[{"kind":"text","text":s}]}]})
    }

    /// Pages of the CLI's PDFs for the word-verify samples (lyset render --pdf).
    #[test]
    fn samples_count_like_the_cli_pdfs() {
        let expected = [
            ("1e7d-lesson", 5), ("1e7d-test-1-teacher", 2), ("1e84-activity-1-crossword-teacher", 2),
            ("14a5-worksheet-2-teacher", 2), ("18e3-activity-1-cteni-s-porozumenim-teacher", 3),
            ("148f-test-1-teacher", 2), ("6901-worksheet-2-teacher", 2),
            ("afdc-activity-2-flashcards-teacher", 2), ("emoji-cards", 1),
        ];
        let dir = concat!(env!("CARGO_MANIFEST_DIR"), "/../tools/word-verify/samples");
        for (name, pages) in expected {
            let json = std::fs::read_to_string(format!("{dir}/{name}.ir.json")).unwrap();
            let out: serde_json::Value = serde_json::from_str(&count_pages(&json)).unwrap();
            assert_eq!(out["pages"], pages, "{name}: {out}");
            assert_eq!(out["approximate"], false, "{name}");
        }
    }

    #[test]
    fn only_text_the_lean_build_could_lay_out_differently_is_approximate() {
        for exact in ["Žluťoučký kůň ∈ ∅ ⇒ α β Ω Привет ✓ ☐ 😀 🇨🇿", "العربية 你好 हिन्दी ש\u{00AD}"] {
            assert_eq!(count(text(exact))["approximate"], false, "{exact}");
        }
        for approximate in ["ภาษาไทย", "ພາສາລາວ", "soukromý \u{F004}"] {
            assert_eq!(count(text(approximate))["approximate"], true, "{approximate}");
        }
    }
}
