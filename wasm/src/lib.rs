//! Browser page counter: the lyset layout engine without DOCX or PDF output.
//!
//! `count_pages(irJson)` returns `{"pages", "approximate", "warnings"}` or
//! `{"error"}`, both as JSON strings. Pictures may be sent as
//! `{"measure": {"width", "height"}, "mime", ...}` (pixels) instead of bytes.
//! A panic aborts and traps; prefer a new instance after a trap.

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
    let mut counter = COUNTER.with(Cell::take).unwrap_or_default();
    let out = counter.count_json(ir_json);
    COUNTER.with(|cell| cell.set(Some(counter)));
    out
}
