//! lyset: render a print-document IR to DOCX, PDF, and page PNGs via rdocx.
//!
//! The `lyset` binary is the command-line host. [`count`] lays a document
//! out with the same engine for its page count only, without writing DOCX or
//! PDF; the WebAssembly page counter in `wasm/` exposes it to browsers.

pub mod count;
pub mod ir;
#[cfg(feature = "lean-fonts")]
mod lean_coverage;
pub mod render;
mod theme;
