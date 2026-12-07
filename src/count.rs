//! Page count of a print document without serializing DOCX or PDF.
//!
//! Lays the document out exactly as `lyset render` does before writing its
//! PDF, so the count equals that PDF's page count.

use std::io::{Cursor, Read, Write};
use std::sync::OnceLock;

use docx_zip::{write::SimpleFileOptions, CompressionMethod, ZipArchive, ZipWriter};
use rdocx::Document;
use regex::{Captures, Regex};
use serde::Serialize;

use crate::ir::PrintDocument;
use crate::render;

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
pub struct PageCount {
    pub pages: usize,
    /// The host prints this document from its HTML `presentation` in a
    /// browser. The count comes from the native fallback layout instead.
    pub approximate: bool,
    pub warnings: Vec<String>,
}

/// Counts pages and keeps the layout engine of the last document, so a
/// sequence of counts reuses its loaded fonts and shaping caches.
#[derive(Default)]
pub struct Counter {
    previous: Option<Document>,
}

impl Counter {
    pub fn new() -> Counter {
        Counter::default()
    }

    pub fn count(&mut self, ir: &PrintDocument) -> Result<PageCount, String> {
        self.count_with_font_percent(ir, 100)
    }

    /// Count with the host's `fontSizePercent` applied to the Word file
    /// (see [`scale_docx_fonts`]); 100 is the document as rendered.
    pub fn count_with_font_percent(&mut self, ir: &PrintDocument, font_percent: u32) -> Result<PageCount, String> {
        let (doc, report) = render::render(ir)?;
        let mut doc = if font_percent == 100 {
            doc
        } else {
            let mut doc = doc;
            let bytes = doc.to_bytes().map_err(|e| format!("save docx: {e}"))?;
            let scaled = scale_docx_fonts(&bytes, font_percent as f64 / 100.0)?;
            Document::from_bytes(&scaled).map_err(|e| format!("reopen scaled docx: {e}"))?
        };
        if let Some(previous) = self.previous.as_mut() {
            // Refused (different embedded fonts) leaves a fresh engine.
            doc.transfer_reusable_bundled_fallback_layout_from(previous, &[]);
        }
        let result = layout_pages(&doc);
        self.previous = Some(doc);
        let pages = result?;
        let mut warnings = report.warnings;
        warnings.sort();
        warnings.dedup();
        let approximate = ir.presentation.is_some() || uses_left_out_fonts(ir);
        Ok(PageCount { pages, approximate, warnings })
    }

    /// JSON in, JSON out: `{"pages", "approximate", "warnings"}` or `{"error"}`.
    /// The host field `fontSizePercent` (an integer 50–200, else 100) is
    /// accepted here and applied like the host applies it to the Word file.
    pub fn count_json(&mut self, ir_json: &str) -> String {
        let outcome = serde_json::from_str::<serde_json::Value>(ir_json)
            .map_err(|e| format!("invalid IR: {e}"))
            .and_then(|mut value| {
                let percent = value.as_object_mut()
                    .and_then(|object| object.remove("fontSizePercent"))
                    .map_or(100, |v| font_percent(&v));
                let ir = serde_json::from_value::<PrintDocument>(value).map_err(|e| format!("invalid IR: {e}"))?;
                self.count_with_font_percent(&ir, percent)
            });
        match outcome {
            Ok(count) => serde_json::to_string(&count).unwrap_or_else(|e| error_json(&e.to_string())),
            Err(message) => error_json(&message),
        }
    }
}

/// One-off count (a fresh layout engine).
pub fn count_pages(ir: &PrintDocument) -> Result<PageCount, String> {
    Counter::new().count(ir)
}

/// The host's printFontPercent: an integer from 50 to 200, otherwise 100.
fn font_percent(value: &serde_json::Value) -> u32 {
    match value.as_f64() {
        Some(v) if v.fract() == 0.0 && (50.0..=200.0).contains(&v) => v as u32,
        _ => 100,
    }
}

/// The host's scaleDocxFonts (print-font-docx.ts): in every `word/*.xml`
/// part, each `w:sz` / `w:szCs` value and each exact or atLeast
/// `w:spacing` line height is multiplied by `factor` and rounded.
pub fn scale_docx_fonts(bytes: &[u8], factor: f64) -> Result<Vec<u8>, String> {
    static SIZE: OnceLock<Regex> = OnceLock::new();
    static SPACING: OnceLock<Regex> = OnceLock::new();
    static FIXED_RULE: OnceLock<Regex> = OnceLock::new();
    static LINE: OnceLock<Regex> = OnceLock::new();
    let size = SIZE.get_or_init(|| Regex::new(r#"(<w:sz(?:Cs)?\b[^>]*\bw:val=["'])(\d+)(["'])"#).unwrap());
    let spacing = SPACING.get_or_init(|| Regex::new(r#"<w:spacing\b[^>]*>"#).unwrap());
    let fixed_rule = FIXED_RULE.get_or_init(|| Regex::new(r#"w:lineRule=["'](?:exact|atLeast)["']"#).unwrap());
    let line = LINE.get_or_init(|| Regex::new(r#"(w:line=["'])(\d+)(["'])"#).unwrap());
    let scale = |caps: &Captures, min: f64| -> String {
        let value: f64 = caps[2].parse().unwrap_or(0.0);
        format!("{}{}{}", &caps[1], (value * factor).round().max(min) as u64, &caps[3])
    };

    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|e| format!("read docx: {e}"))?;
    let mut out = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("read docx: {e}"))?;
        let name = entry.name().map_err(|e| format!("read docx: {e}"))?.into_owned();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).map_err(|e| format!("read docx {name}: {e}"))?;
        if name.starts_with("word/") && name.ends_with(".xml") {
            if let Ok(xml) = std::str::from_utf8(&data) {
                let xml = size.replace_all(xml, |caps: &Captures| scale(caps, 1.0));
                let xml = spacing.replace_all(&xml, |caps: &Captures| {
                    let tag = &caps[0];
                    if fixed_rule.is_match(tag) {
                        line.replace(tag, |caps: &Captures| scale(caps, 0.0)).into_owned()
                    } else {
                        tag.to_owned()
                    }
                });
                data = xml.into_owned().into_bytes();
            }
        }
        out.start_file(name.as_str(), options).map_err(|e| format!("write docx {name}: {e}"))?;
        out.write_all(&data).map_err(|e| format!("write docx {name}: {e}"))?;
    }
    Ok(out.finish().map_err(|e| format!("write docx: {e}"))?.into_inner())
}

#[cfg(not(feature = "lean-fonts"))]
fn uses_left_out_fonts(_ir: &PrintDocument) -> bool {
    false
}

/// Whether some text could be laid out differently without the bundled font
/// the lean build leaves out (src/lean_coverage.rs), or is complex-script text
/// (Thai, Lao, Khmer, Myanmar), which the lean build breaks without the ICU
/// word models. Fallback can reach any character, so every string counts.
#[cfg(feature = "lean-fonts")]
fn uses_left_out_fonts(ir: &PrintDocument) -> bool {
    use crate::lean_coverage::RISKY;
    use rdocx::{equation_from_latex, equation_from_mathml, OfficeMath};
    use serde_json::Value;

    fn risky(text: &str) -> bool {
        text.chars().any(|c| {
            let code = c as u32;
            unicode_linebreak::break_property(code) == unicode_linebreak::BreakClass::ComplexContext
                || RISKY.iter().any(|&(start, end)| (start..=end).contains(&code))
        })
    }
    fn walk(value: &Value) -> bool {
        match value {
            Value::String(s) => risky(s),
            Value::Array(items) => items.iter().any(walk),
            Value::Object(map) => {
                if map.get("kind").and_then(Value::as_str) == Some("math") {
                    // Entities and TeX commands become characters only after conversion.
                    let converted = match map.get("mathml").and_then(Value::as_str) {
                        Some(mathml) => equation_from_mathml(mathml),
                        None => equation_from_latex(map.get("tex").and_then(Value::as_str).unwrap_or("")),
                    };
                    let xml = converted.ok().and_then(|c| OfficeMath::inline(c.value.expressions).to_xml().ok());
                    if xml.is_some_and(|xml| risky(&String::from_utf8_lossy(&xml))) {
                        return true;
                    }
                }
                map.iter().any(|(key, v)| !matches!(key.as_str(), "data" | "html" | "css" | "presentation") && walk(v))
            }
            _ => false,
        }
    }
    // Serialization cannot fail for plain data; if it did, approximate is the safe side.
    serde_json::to_value(ir).map_or(true, |value| walk(&value))
}

fn error_json(message: &str) -> String {
    serde_json::json!({ "error": message }).to_string()
}

/// Bundled-font layout with the document's own engine: the deterministic
/// tier `Document::layout` and PDF export use, including the math check the
/// CLI applies before writing either format.
fn layout_pages(doc: &Document) -> Result<usize, String> {
    let layout = doc.layout_with_fonts_and_bundled_fallback(&[])
        .map_err(|e| format!("math layout preflight: {e}"))?;
    let math_errors: Vec<_> = layout.layout.diagnostics.iter()
        .filter(|d| d.message.contains("OfficeMath"))
        .map(|d| d.message.as_str()).collect();
    if !math_errors.is_empty() {
        return Err(format!("cannot export document with unrenderable math: {}", math_errors.join("; ")));
    }
    Ok(layout.layout.pages.len())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn samples() -> Vec<(String, String)> {
        let dir = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("tools/word-verify/samples");
        let mut out: Vec<_> = std::fs::read_dir(dir).unwrap()
            .map(|e| e.unwrap().path())
            .filter(|p| p.to_string_lossy().ends_with(".ir.json"))
            .map(|p| (p.file_name().unwrap().to_string_lossy().into_owned(), std::fs::read_to_string(&p).unwrap()))
            .collect();
        out.sort();
        out
    }

    /// Pages the PDF export lays out: `Document::layout` of a fresh document.
    fn export_pages(json: &str) -> usize {
        let ir: PrintDocument = serde_json::from_str(json).unwrap();
        let (doc, _) = render::render(&ir).unwrap();
        doc.layout().unwrap().layout.pages.len()
    }

    #[test]
    fn counts_equal_export_layout_with_and_without_engine_reuse() {
        let samples = samples();
        assert!(samples.len() >= 5);
        let mut reused = Counter::new();
        // Twice through, so every document also follows a different one.
        for (name, json) in samples.iter().chain(samples.iter().rev()) {
            let expected = export_pages(json);
            let ir: PrintDocument = serde_json::from_str(json).unwrap();
            assert_eq!(count_pages(&ir).unwrap().pages, expected, "{name} fresh");
            assert_eq!(reused.count(&ir).unwrap().pages, expected, "{name} reused");
        }
    }

    #[test]
    fn json_reports_pages_and_errors() {
        let mut counter = Counter::new();
        let ok: serde_json::Value = serde_json::from_str(&counter.count_json(
            r#"{"version":1,"locale":"cs","kind":"worksheet","title":"T","blocks":[{"kind":"paragraph","content":[{"kind":"text","text":"Ahoj"}]}]}"#,
        )).unwrap();
        assert_eq!(ok["pages"], 1);
        assert_eq!(ok["approximate"], false);
        assert!(ok["warnings"].as_array().unwrap().is_empty());
        let bad: serde_json::Value = serde_json::from_str(&counter.count_json("{}")).unwrap();
        assert!(bad["error"].as_str().unwrap().starts_with("invalid IR"));
    }

    #[test]
    fn font_size_percent_is_applied_like_the_host_scales_the_word_file() {
        let (_, json) = samples().into_iter().find(|(name, _)| name.contains("lesson")).unwrap();
        let mut value: serde_json::Value = serde_json::from_str(&json).unwrap();
        let plain = export_pages(&json);
        let mut counter = Counter::new();
        let mut pages_at = |percent: serde_json::Value| {
            value["fontSizePercent"] = percent;
            let out: serde_json::Value = serde_json::from_str(&counter.count_json(&value.to_string())).unwrap();
            out["pages"].as_u64().unwrap_or_else(|| panic!("{out}")) as usize
        };
        assert_eq!(pages_at(serde_json::json!(100)), plain);
        // Outside the host's range is the default, as in printFontPercent.
        assert_eq!(pages_at(serde_json::json!(20)), plain);
        assert_eq!(pages_at(serde_json::json!(130.5)), plain);
        assert!(pages_at(serde_json::json!(160)) > plain);
        assert!(pages_at(serde_json::json!(60)) < plain);
    }

    #[test]
    fn docx_font_scaling_matches_the_host_rewrite() {
        let ir: PrintDocument = serde_json::from_str(r#"{"version":1,"locale":"cs","kind":"worksheet","title":"T",
            "blocks":[{"kind":"paragraph","content":[{"kind":"text","text":"Ahoj"}]}]}"#).unwrap();
        let (mut doc, _) = render::render(&ir).unwrap();
        let scaled = scale_docx_fonts(&doc.to_bytes().unwrap(), 1.5).unwrap();
        let mut archive = ZipArchive::new(Cursor::new(&scaled)).unwrap();
        let mut xml = String::new();
        archive.by_name("word/document.xml").unwrap().read_to_string(&mut xml).unwrap();
        // 10.5 pt body text (21 half-points) becomes 31.5 → 32, as Math.round does.
        assert!(xml.contains(r#"<w:sz w:val="32"/>"#), "{xml}");
        assert!(!xml.contains(r#"<w:sz w:val="21"/>"#));
    }

    #[test]
    fn html_presentation_counts_the_native_fallback_as_approximate() {
        let ir: PrintDocument = serde_json::from_str(r#"{"version":1,"locale":"cs","kind":"worksheet","title":"T",
            "presentation":{"kind":"html","html":"<!DOCTYPE html><p>x</p>"},
            "blocks":[{"kind":"paragraph","content":[{"kind":"text","text":"Ahoj"}]}]}"#).unwrap();
        let count = count_pages(&ir).unwrap();
        assert_eq!((count.pages, count.approximate), (1, true));
    }

    #[test]
    fn measure_pictures_lay_out_like_real_ones_of_that_size() {
        // A real 1600×1200 PNG header and a measure-only picture of that size.
        let mut png = Vec::new();
        png.extend_from_slice(&[0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13, b'I', b'H', b'D', b'R']);
        png.extend_from_slice(&1600u32.to_be_bytes());
        png.extend_from_slice(&1200u32.to_be_bytes());
        png.extend_from_slice(&[8, 2, 0, 0, 0, 0, 0, 0, 0]);
        use base64::Engine;
        let data = base64::engine::general_purpose::STANDARD.encode(&png);
        let doc = |image: serde_json::Value| -> PrintDocument {
            let blocks: Vec<_> = (0..7).map(|i| serde_json::json!([
                {"kind":"paragraph","content":[{"kind":"text","text":format!("Obrázek {i}")}]},
                {"kind":"image","image":image.clone()}
            ])).flat_map(|pair| pair.as_array().unwrap().clone()).collect();
            serde_json::from_value(serde_json::json!({"version":1,"locale":"cs","kind":"worksheet","title":"T","blocks":blocks})).unwrap()
        };
        let real = doc(serde_json::json!({"data": data, "mime": "image/png"}));
        let measured = doc(serde_json::json!({"measure": {"width": 1600, "height": 1200}, "mime": "image/png"}));
        let real_count = count_pages(&real).unwrap();
        let measured_count = count_pages(&measured).unwrap();
        assert!(real_count.pages > 1);
        assert_eq!(measured_count.pages, real_count.pages);
        assert!(measured_count.warnings.is_empty(), "{:?}", measured_count.warnings);
        // The stand-in is one decodable picture part, so it draws without diagnostics.
        let (doc, _) = render::render(&measured).unwrap();
        let layout = doc.layout().unwrap();
        assert!(layout.layout.diagnostics.iter().all(|d| !d.message.contains("picture")), "{:?}",
            layout.layout.diagnostics.iter().map(|d| &d.message).collect::<Vec<_>>());
    }

    #[test]
    fn margin_presets_affect_page_counts_with_and_without_watermark() {
        // 8 long paragraphs with short words so line wrapping scales smoothly
        // with width and height across narrow, normal, and wide margins.
        let blocks: Vec<_> = (0..8)
            .map(|i| {
                serde_json::json!({
                    "kind": "paragraph",
                    "content": [{
                        "kind": "text",
                        "text": format!("Úloha {i}: {}", "Slovo ".repeat(555))
                    }]
                })
            })
            .collect();
        // Realistic horizontal brand watermark: 220×40 px at widthMm=22 → 4.0 mm tall.
        let watermark = serde_json::json!({
            "image": { "measure": { "width": 220, "height": 40 }, "mime": "image/png", "alt": "Brand" },
            "widthMm": 22
        });

        let build = |margins: [f64; 4], with_watermark: bool| -> serde_json::Value {
            let mut value = serde_json::json!({
                "version": 1,
                "locale": "cs",
                "kind": "worksheet",
                "title": "Okraje",
                "page": { "marginsMm": margins },
                "blocks": blocks,
            });
            if with_watermark {
                value["watermark"] = watermark.clone();
            }
            value
        };

        let mut counter = Counter::new();
        let presets = [[7.0, 7.0, 7.0, 7.0], [12.0, 14.0, 12.0, 14.0], [18.0, 22.0, 18.0, 22.0]];

        let mut plain_counts = Vec::new();
        let mut mark_counts = Vec::new();
        for margins in presets {
            for (with_mark, out_vec) in [(false, &mut plain_counts), (true, &mut mark_counts)] {
                let json = build(margins, with_mark).to_string();
                let counted: serde_json::Value = serde_json::from_str(&counter.count_json(&json)).unwrap();
                assert!(counted["warnings"].as_array().unwrap().is_empty(), "{counted}");
                let wasm_pages = counted["pages"].as_u64().unwrap() as usize;
                let ir: PrintDocument = serde_json::from_str(&json).unwrap();
                let (doc, report) = render::render(&ir).unwrap();
                assert!(report.warnings.is_empty(), "{:?}", report.warnings);
                let layout_pages = doc.layout().unwrap().layout.pages.len();
                assert_eq!(wasm_pages, layout_pages, "margins {margins:?} watermark={with_mark}");
                out_vec.push(wasm_pages);
            }
        }
        assert!(
            plain_counts[0] < plain_counts[1] && plain_counts[1] < plain_counts[2],
            "expected narrow < normal < wide without watermark, got {plain_counts:?}"
        );
        assert!(
            mark_counts[0] < mark_counts[1] && mark_counts[1] < mark_counts[2],
            "expected narrow < normal < wide with watermark, got {mark_counts:?}"
        );
        // Narrow [7,7,7,7] with a 4 mm watermark must NOT inflate the bottom margin beyond 7 mm.
        assert_eq!(
            mark_counts[0], plain_counts[0],
            "narrow margins with watermark must not inflate bottom margin: {mark_counts:?} vs {plain_counts:?}"
        );

        // Also check the exact w:bottom and w:footer in <w:pgMar> for narrow + watermark:
        let narrow_mark_ir: PrintDocument = serde_json::from_value(build([7.0, 7.0, 7.0, 7.0], true)).unwrap();
        let (mut doc, _) = render::render(&narrow_mark_ir).unwrap();
        let bytes = doc.to_bytes().unwrap();
        let mut archive = ZipArchive::new(Cursor::new(&bytes)).unwrap();
        let mut xml = String::new();
        archive.by_name("word/document.xml").unwrap().read_to_string(&mut xml).unwrap();
        let start = xml.find("<w:pgMar").expect("w:pgMar");
        let pg_mar = &xml[start..start + xml[start..].find('>').unwrap() + 1];
        // footer_dist = (7.0 - 4.0 - 0.5) = 2.5 mm ≈ 142 twips; bottom = 7.0 mm ≈ 397 twips.
        let extract_twips = |attr: &str| -> u64 {
            let needle = format!(r#"w:{attr}=""#);
            let pos = pg_mar.find(&needle).unwrap_or_else(|| panic!("missing {attr} in {pg_mar}")) + needle.len();
            let end = pg_mar[pos..].find('"').unwrap();
            pg_mar[pos..pos + end].parse().unwrap()
        };
        let bottom_mm = extract_twips("bottom") as f64 / 56.6929;
        let footer_mm = extract_twips("footer") as f64 / 56.6929;
        assert!((bottom_mm - 7.0).abs() < 0.2, "bottom margin {bottom_mm:.2} mm in {pg_mar}");
        assert!(
            footer_mm + 4.0 <= 7.0 + 0.1,
            "footer_dist ({footer_mm:.2} mm) + mark height (4.0 mm) must stay within 7.0 mm margin: {pg_mar}"
        );

        // Tight bottom-edge check: 274 mm spacer + 1 line (~6.6 mm) = ~280.6 mm.
        // Fits on 1 page with narrow [7,7,7,7] margins (283 mm usable height) BOTH
        // without watermark and with a 4 mm watermark (would spill to 2 pages if
        // footer distance inflated the bottom margin), and spills to 2 pages on normal [12,14,12,14].
        let edge_doc = |margins: [f64; 4], with_mark: bool| {
            let mut value = serde_json::json!({
                "version": 1,
                "locale": "cs",
                "kind": "worksheet",
                "title": "Okraj",
                "page": { "marginsMm": margins },
                "blocks": [
                    { "kind": "spacer", "heightMm": 274.0 },
                    { "kind": "paragraph", "content": [{ "kind": "text", "text": "SPODEK" }] }
                ],
            });
            if with_mark {
                value["watermark"] = watermark.clone();
            }
            value.to_string()
        };
        let count_one = |c: &mut Counter, json: &str| -> usize {
            let out: serde_json::Value = serde_json::from_str(&c.count_json(json)).unwrap();
            out["pages"].as_u64().unwrap() as usize
        };
        assert_eq!(count_one(&mut counter, &edge_doc([7.0, 7.0, 7.0, 7.0], false)), 1);
        assert_eq!(count_one(&mut counter, &edge_doc([7.0, 7.0, 7.0, 7.0], true)), 1);
        assert_eq!(count_one(&mut counter, &edge_doc([12.0, 14.0, 12.0, 14.0], false)), 2);
    }
}
