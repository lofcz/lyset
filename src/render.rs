//! IR → rdocx `Document`.
//!
//! The renderer owns every visual decision (type scale, spacing, colours,
//! gutters). Content flows into either the document body or a table cell
//! (panels, facts, galleries, option grids are all tables), abstracted by
//! [`Sink`]. Widths are tracked explicitly in millimetres because Word tables
//! need fixed column widths to paginate identically in Word and in the PDF
//! layout engine.

use std::collections::HashMap;
use std::hash::{Hash, Hasher};

use base64::Engine;
use unicode_segmentation::UnicodeSegmentation;
use rdocx::{
    Alignment, BodyContentRef, BorderStyle, Cell, Document, HalfPoint, HdrFtrType, Length,
    MathProperties, OfficeMath, Paragraph, ParagraphBorderEdge, RunProperties, Table, TabAlignment,
    UnderlineStyle, VMerge, VerticalAlignment, equation_from_latex, equation_from_mathml,
};

use crate::ir::{
    Align, Block, CardItem, CheckShape, Field, GridAlign, GridCell, Image, Inline, ListItem,
    OptionItem, OptionMarker, Orientation, PanelVariant, ParagraphStyle, PrintDocument, TableCell,
    TableStyle, Tone, VAlign,
};
use crate::theme::{self as t, panel_colors};

// ---------------------------------------------------------------------------
// Public entry
// ---------------------------------------------------------------------------

pub struct RenderReport {
    pub warnings: Vec<String>,
}

pub fn render(ir: &PrintDocument) -> Result<(Document, RenderReport), String> {
    if ir.version != 1 {
        return Err(format!("unsupported IR version {}", ir.version));
    }
    fn check_html(value: &serde_json::Value) -> Result<(), String> {
        match value {
            serde_json::Value::Array(items) => {
                for item in items { check_html(item)?; }
            }
            serde_json::Value::Object(object) => {
                if object.get("kind").and_then(|kind| kind.as_str()) == Some("html") &&
                    object.get("fallback").and_then(|blocks| blocks.as_array()).is_some_and(|blocks| blocks.is_empty()) {
                    return Err("HTML/CSS block has no prepared Word fallback; browser preparation is required".into());
                }
                for child in object.values() { check_html(child)?; }
            }
            _ => {}
        }
        Ok(())
    }
    check_html(&serde_json::to_value(&ir.blocks).map_err(|error| error.to_string())?)?;
    let mut doc = Document::new();
    // Lyset applies presentation directly to runs and paragraphs. Use the
    // strict Word-compatible styles profile instead of emitting the richer
    // built-in style graph, which Word's parser rejects in exported sheets.
    doc.use_word_safe_styles();
    // Without an explicit version, Word opens new exports in Word 2007 compatibility mode.
    doc.set_compatibility_setting(
        "compatibilityMode",
        "http://schemas.microsoft.com/office/word",
        "15",
    ).map_err(|e| format!("set Word compatibility mode: {e}"))?;
    let mut math_props = MathProperties::new();
    math_props.math_font = Some(t::FONT_MATH.to_string());
    doc.set_math_properties(math_props)
        .map_err(|e| format!("set Word math properties: {e}"))?;
    // The outline emoji font is ~870 KB. Embed it only when some text in the
    // IR has a glyph in it; otherwise every export would carry it unused.
    if ir_needs_emoji_font(ir) {
        embed_emoji_font(&mut doc)?;
    }
    if ir_has_checks(&ir.blocks) || ir_needs_font(ir, uses_symbol_font) {
        embed_fallback_font(&mut doc, SYMBOL_FAMILY, SYMBOL_FONT,
            "{E56D79CF-7D91-47E4-9802-B4E5C65EBE69}", "Noto Sans Symbols 2")?;
    }
    let mut ctx = Ctx::new(ir)?;

    // Page geometry.
    let (page_w, page_h) = match ir.page.as_ref().and_then(|p| p.orientation) {
        Some(Orientation::Landscape) => (t::PAGE_H_MM, t::PAGE_W_MM),
        _ => (t::PAGE_W_MM, t::PAGE_H_MM),
    };
    let m = match ir.page.as_ref().and_then(|p| p.margins_mm) {
        Some(m) => {
            let valid = m.iter().all(|v| v.is_finite() && *v >= 0.0)
                && m[1] + m[3] < page_w - 20.0
                && m[0] + m[2] < page_h - 20.0;
            if valid {
                m
            } else {
                ctx.warnings.push(format!(
                    "page.marginsMm {:?} is invalid for {:.0}×{:.0} mm page; falling back to defaults",
                    m, page_w, page_h
                ));
                t::MARGINS_MM
            }
        }
        None => t::MARGINS_MM,
    };
    doc.set_page_size(Length::mm(page_w), Length::mm(page_h));
    // Word's page setup and the printer's paper feed read the orientation, not only the size.
    if page_w > page_h {
        doc.set_landscape();
    }
    doc.set_margins(Length::mm(m[0]), Length::mm(m[1]), Length::mm(m[2]), Length::mm(m[3]));
    ctx.content_w = page_w - m[1] - m[3];
    doc.set_title(&ir.title);
    doc.set_author("lyset");

    // Pre-embed every image and hyperlink so cells can reference them.
    collect_assets(&mut doc, &mut ctx, &ir.blocks);

    let frame = Frame::new(ctx.content_w);
    render_blocks(&mut doc, &mut ctx, &frame, &ir.blocks);
    flatten_gaps_before_page_ends(&mut doc);

    install_header_footer(&mut doc, &mut ctx, ir, m);

    Ok((doc, RenderReport { warnings: ctx.warnings }))
}

/// Production has no system fonts. Supply outline emoji as a document font
/// so coverage fallback works for both PDF and a reopened DOCX. Color bitmap
/// fonts cannot supply the outlines needed by the native PDF renderer.
fn embed_emoji_font(doc: &mut Document) -> Result<(), String> {
    embed_fallback_font(doc, "Noto Emoji", EMOJI_FONT,
        "{B0E6E576-8D74-4C44-97D7-EF7CD297A018}", "Noto Emoji")
}

fn embed_fallback_font(doc: &mut Document, family: &str, bytes: &[u8], key: &str, license_name: &str) -> Result<(), String> {
    doc.set_font(rdocx::FontDefinition::new(family))
        .map_err(|e| format!("register {family} font: {e}"))?;
    doc.embed_font(family, rdocx::EmbeddedFont::new(
        rdocx::EmbeddedFontKind::Regular,
        bytes.to_vec(),
        key,
        rdocx::FontEmbeddingLicense::new(true, format!("SIL Open Font License 1.1 ({license_name})")),
    )).map_err(|e| format!("embed {family} font: {e}"))
}

// ---------------------------------------------------------------------------
// Context
// ---------------------------------------------------------------------------

struct EmbeddedImage {
    rel_id: String,
    width_px: u32,
    height_px: u32,
}

struct Ctx {
    accent: String,
    content_w: f64,
    images: HashMap<u64, EmbeddedImage>,
    links: HashMap<String, String>,
    warnings: Vec<String>,
    image_seq: usize,
    /// Shared picture part for `measure` stand-ins.
    stand_in_rel: Option<String>,
    /// Keep-with-next policy for paragraphs created by the block being
    /// rendered (small tasks stay on one page as a chain).
    keep: Keep,
}

/// Which of a block's paragraphs / table rows get `keepNext`.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Keep {
    Off,
    /// Every paragraph and row: the block is followed by more of the same task.
    All,
    /// All but the final paragraph / row: the block closes the chain.
    ExceptLast,
}

impl Ctx {
    fn new(ir: &PrintDocument) -> Result<Self, String> {
        let accent = ir.theme.as_ref().and_then(|th| th.accent.as_deref())
            .unwrap_or(t::DEFAULT_ACCENT).trim();
        let accent = accent.strip_prefix('#').unwrap_or(accent);
        if !matches!(accent.len(), 3 | 6) || !accent.bytes().all(|b| b.is_ascii_hexdigit()) {
            return Err("theme accent must be a 3- or 6-digit hexadecimal colour".to_string());
        }
        // OOXML requires six hex digits, even when the input uses CSS shorthand.
        let accent = if accent.len() == 3 {
            accent.chars().flat_map(|c| [c, c]).collect::<String>()
        } else {
            accent.to_string()
        }.to_uppercase();
        Ok(Ctx {
            accent,
            content_w: 0.0,
            images: HashMap::new(),
            links: HashMap::new(),
            warnings: Vec::new(),
            image_seq: 0,
            stand_in_rel: None,
            keep: Keep::Off,
        })
    }

    fn tone_color(&self, tone: Tone) -> String {
        match tone {
            Tone::Default => t::INK.to_string(),
            Tone::Muted => t::MUTED.to_string(),
            Tone::Accent => self.accent.clone(),
            Tone::Answer => t::ANSWER.to_string(),
        }
    }
}

/// Horizontal extent available to the content being rendered.
#[derive(Clone, Copy)]
struct Frame {
    /// Full width of the container in mm (body or cell).
    width: f64,
    /// Left indent inside that container (tasks, nested lists).
    indent: f64,
    /// Nesting depth of lists (drives marker style: 1. → a. → i.).
    list_depth: u8,
}

impl Frame {
    fn new(width: f64) -> Frame {
        Frame { width, indent: 0.0, list_depth: 0 }
    }
    fn inner_width(&self) -> f64 {
        (self.width - self.indent).max(10.0)
    }
    fn indented(&self, by: f64) -> Frame {
        Frame { width: self.width, indent: self.indent + by, list_depth: self.list_depth }
    }
    fn nested_list(&self, by: f64) -> Frame {
        Frame { width: self.width, indent: self.indent + by, list_depth: self.list_depth.saturating_add(1) }
    }
}

fn ordered_marker(depth: u8, n: i64) -> String {
    match depth % 3 {
        0 => format!("{n}."),
        1 => {
            let idx = ((n - 1).max(0) % 26) as u8;
            format!("{}.", (b'a' + idx) as char)
        }
        _ => format!("{}.", roman_lower(n)),
    }
}

fn roman_lower(mut n: i64) -> String {
    if n <= 0 || n >= 4000 {
        return n.to_string();
    }
    const T: [(i64, &str); 13] = [
        (1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i"),
    ];
    let mut out = String::new();
    for (v, r) in T {
        while n >= v {
            out.push_str(r);
            n -= v;
        }
    }
    out
}

fn image_key(image: &Image) -> u64 {
    let mut h = std::collections::hash_map::DefaultHasher::new();
    image.data.hash(&mut h);
    image.path.hash(&mut h);
    if let Some(size) = measure_only(image) {
        size.hash(&mut h);
    }
    h.finish()
}

/// A valid 1×1 PNG drawn in place of every `measure` picture.
const STAND_IN_PNG: &[u8] = &[
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4,
    0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0x00, 0x01, 0x00, 0x00,
    0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE,
    0x42, 0x60, 0x82,
];

/// Pixel size of a picture sent as `measure` without bytes. Real bytes win.
fn measure_only(image: &Image) -> Option<(u32, u32)> {
    let size = image.measure.filter(|_| image.data.is_none() && image.path.is_none())?;
    let px = |v: f64| if v.is_finite() { v.round().clamp(1.0, 1_000_000.0) as u32 } else { 1 };
    Some((px(size.width), px(size.height)))
}

/// Raw picture bytes from `data` (base64) or `path`; the message names the
/// source so a warning points at the right thing.
fn image_bytes(image: &Image) -> Result<Vec<u8>, String> {
    match (&image.data, &image.path) {
        (Some(data), None) => base64::engine::general_purpose::STANDARD
            .decode(data.trim())
            .map_err(|e| format!("invalid base64 ({e})")),
        (None, Some(path)) => std::fs::read(path).map_err(|e| format!("read {}: {e}", path.display())),
        (Some(_), Some(_)) => Err("both data and path given".to_string()),
        (None, None) => Err("neither data nor path given".to_string()),
    }
}

fn collect_assets(doc: &mut Document, ctx: &mut Ctx, blocks: &[Block]) {
    for block in blocks {
        match block {
            Block::Html { fallback, .. } => collect_assets(doc, ctx, fallback),
            Block::Image { image, .. } => embed_image(doc, ctx, image),
            Block::Gallery { images } => images.iter().for_each(|i| embed_image(doc, ctx, i)),
            Block::Options { items, .. } => {
                for item in items {
                    collect_inline_assets(doc, ctx, &item.content);
                    if let Some(img) = &item.image {
                        embed_image(doc, ctx, img);
                    }
                }
            }
            Block::Heading { content, .. } => collect_inline_assets(doc, ctx, content),
            Block::Paragraph { content, trailing, .. } => {
                collect_inline_assets(doc, ctx, content);
                if let Some(tr) = trailing {
                    collect_inline_assets(doc, ctx, tr);
                }
            }
            Block::List { items, .. } => collect_list_assets(doc, ctx, items),
            Block::Table { rows, .. } => {
                for row in rows {
                    for cell in row {
                        collect_assets(doc, ctx, &cell.blocks);
                    }
                }
            }
            Block::Cards { items, .. } => {
                for item in items {
                    for part in &item.parts {
                        collect_assets(doc, ctx, &part.blocks);
                    }
                }
            }
            Block::Panel { blocks, .. } => collect_assets(doc, ctx, blocks),
            Block::Facts { rows } => rows.iter().for_each(|r| collect_assets(doc, ctx, &r.blocks)),
            Block::Task { prompt, blocks, .. } => {
                collect_inline_assets(doc, ctx, prompt);
                collect_assets(doc, ctx, blocks);
            }
            _ => {}
        }
    }
}

fn collect_list_assets(doc: &mut Document, ctx: &mut Ctx, items: &[ListItem]) {
    for item in items {
        collect_inline_assets(doc, ctx, &item.content);
        if let Some(children) = &item.children {
            collect_assets(doc, ctx, children);
        }
    }
}

fn collect_inline_assets(doc: &mut Document, ctx: &mut Ctx, inlines: &[Inline]) {
    for inline in inlines {
        if let Inline::Html { fallback, .. } = inline { collect_inline_assets(doc, ctx, fallback); }
        if let Inline::Link { href, .. } = inline {
            if !ctx.links.contains_key(href) {
                let rel = doc.add_hyperlink_relationship(href);
                ctx.links.insert(href.clone(), rel);
            }
        }
    }
}

fn embed_image(doc: &mut Document, ctx: &mut Ctx, image: &Image) {
    let key = image_key(image);
    if ctx.images.contains_key(&key) {
        return;
    }
    if let Some((width_px, height_px)) = measure_only(image) {
        // Layout uses only the size; every stand-in shares one 1×1 part.
        let rel_id = match &ctx.stand_in_rel {
            Some(rel_id) => rel_id.clone(),
            None => {
                let rel_id = doc.embed_image(STAND_IN_PNG, "measure.png");
                ctx.stand_in_rel = Some(rel_id.clone());
                rel_id
            }
        };
        ctx.images.insert(key, EmbeddedImage { rel_id, width_px, height_px });
        return;
    }
    let bytes = match image_bytes(image) {
        Ok(b) => b,
        Err(e) => {
            ctx.warnings.push(format!("image: {e}"));
            return;
        }
    };
    let Some(info) = oxml_media::probe(&bytes) else {
        ctx.warnings.push(format!("image: unsupported or corrupt data ({} bytes, {})", bytes.len(), image.mime));
        return;
    };
    let ext = match image.mime.as_str() {
        "image/jpeg" => "jpg",
        "image/gif" => "gif",
        "image/webp" => "webp",
        "image/svg+xml" => "svg",
        _ => "png",
    };
    ctx.image_seq += 1;
    let filename = format!("figure-{}.{ext}", ctx.image_seq);
    let rel_id = doc.embed_image(&bytes, &filename);
    ctx.images.insert(
        key,
        EmbeddedImage { rel_id, width_px: info.width_px, height_px: info.height_px },
    );
}

// ---------------------------------------------------------------------------
// Sink: body or cell
// ---------------------------------------------------------------------------

trait Sink {
    /// Content goes into a table cell rather than onto the page.
    const IS_CELL: bool;
    fn para(&mut self) -> Paragraph<'_>;
    fn table(&mut self, rows: usize, cols: usize) -> Table<'_>;
    /// Adds a picture paragraph; returns it for alignment / spacing.
    fn picture(&mut self, img: &EmbeddedImage, w: Length, h: Length) -> Paragraph<'_>;
    /// Direct paragraphs of this container (not those inside nested tables).
    fn direct_paragraph_count(&self) -> usize;
    fn direct_paragraph(&mut self, index: usize) -> Option<Paragraph<'_>>;
}

impl Sink for Document {
    const IS_CELL: bool = false;
    fn para(&mut self) -> Paragraph<'_> {
        self.add_paragraph("")
    }
    fn table(&mut self, rows: usize, cols: usize) -> Table<'_> {
        self.add_table(rows, cols)
    }
    fn picture(&mut self, img: &EmbeddedImage, w: Length, h: Length) -> Paragraph<'_> {
        // The image was already embedded by collect_assets. Reuse its
        // relationship instead of creating a duplicate media part.
        let mut paragraph = self.add_paragraph("");
        paragraph.add_picture_with_relationship(&img.rel_id, w, h);
        paragraph
    }
    fn direct_paragraph_count(&self) -> usize {
        self.paragraph_count()
    }
    fn direct_paragraph(&mut self, index: usize) -> Option<Paragraph<'_>> {
        self.paragraph_mut(index)
    }
}

impl Sink for Cell<'_> {
    const IS_CELL: bool = true;
    fn para(&mut self) -> Paragraph<'_> {
        self.add_paragraph("")
    }
    fn table(&mut self, rows: usize, cols: usize) -> Table<'_> {
        self.add_table(rows, cols)
    }
    fn picture(&mut self, img: &EmbeddedImage, w: Length, h: Length) -> Paragraph<'_> {
        self.add_picture(&img.rel_id, w, h);
        let last = self.paragraph_count().saturating_sub(1);
        self.paragraph_mut(last).expect("add_picture appends a paragraph")
    }
    fn direct_paragraph_count(&self) -> usize {
        self.paragraph_count()
    }
    fn direct_paragraph(&mut self, index: usize) -> Option<Paragraph<'_>> {
        self.paragraph_mut(index)
    }
}

/// Apply the current keep policy to a finished table: Word keeps a row with
/// the next one when every paragraph in the row has `keepNext`.
fn keep_table_rows(table: &mut Table<'_>, rows: usize, cols: usize, keep: Keep) {
    let limit = match keep {
        Keep::Off => return,
        Keep::All => rows,
        Keep::ExceptLast => rows.saturating_sub(1),
    };
    for r in 0..limit {
        keep_table_row(table, r, cols);
    }
}

fn keep_table_row(table: &mut Table<'_>, row: usize, cols: usize) {
    for c in 0..cols {
        let Some(mut cell) = table.cell(row, c) else { continue };
        for i in 0..cell.paragraph_count() {
            if let Some(mut p) = cell.paragraph_mut(i) {
                p.set_keep_with_next(true);
            }
        }
    }
}

// ---------------------------------------------------------------------------
// Run styling
// ---------------------------------------------------------------------------

#[derive(Clone)]
struct RunStyle {
    size: f64,
    bold: bool,
    italic: bool,
    color: String,
}

impl RunStyle {
    fn body() -> Self {
        RunStyle { size: t::PT_BODY, bold: false, italic: false, color: t::INK.to_string() }
    }
    fn with_size(mut self, size: f64) -> Self {
        self.size = size;
        self
    }
    fn bold(mut self) -> Self {
        self.bold = true;
        self
    }
    fn italic(mut self) -> Self {
        self.italic = true;
        self
    }
    fn color(mut self, hex: &str) -> Self {
        self.color = hex.to_string();
        self
    }
}

#[cfg(not(feature = "lean-fonts"))]
const EMOJI_FONT: &[u8] = include_bytes!("../fonts/NotoEmoji-Regular.ttf");
#[cfg(not(feature = "lean-fonts"))]
const SYMBOL_FONT: &[u8] = include_bytes!("../fonts/NotoSansSymbols2-subset.ttf");
/// Family of the bundled symbol subset (checkmarks, tick targets).
const SYMBOL_FAMILY: &str = "Noto Sans Symbols 2";
// The page counter's layout-only copies (same metrics and character maps).
#[cfg(feature = "lean-fonts")]
const EMOJI_FONT: &[u8] = include_bytes!("../wasm/fonts/NotoEmoji-Regular.ttf");
#[cfg(feature = "lean-fonts")]
const SYMBOL_FONT: &[u8] = include_bytes!("../wasm/fonts/NotoSansSymbols2-subset.ttf");

fn symbol_face() -> &'static ttf_parser::Face<'static> {
    static FACE: std::sync::OnceLock<ttf_parser::Face<'static>> = std::sync::OnceLock::new();
    FACE.get_or_init(|| ttf_parser::Face::parse(SYMBOL_FONT, 0).expect("bundled symbol font"))
}

fn uses_symbol_font(ch: char) -> bool {
    // Geometric shapes in running text stay in the body font; the subset has
    // two of them only for tick targets (`write_check`).
    ch > '\u{7f}' && !('\u{25A0}'..='\u{25FF}').contains(&ch) && !uses_emoji_font(ch) && symbol_face().glyph_index(ch).is_some()
}

/// Keep joined emoji, flags and variation selectors in one font/shaping run.
/// The native renderer otherwise chooses one fallback for the entire run,
/// including Latin letters the emoji font cannot draw.
fn emoji_face() -> &'static ttf_parser::Face<'static> {
    static FACE: std::sync::OnceLock<ttf_parser::Face<'static>> = std::sync::OnceLock::new();
    FACE.get_or_init(|| ttf_parser::Face::parse(EMOJI_FONT, 0).expect("bundled emoji font"))
}

fn uses_emoji_font(ch: char) -> bool {
    ch > '\u{7f}' && emoji_face().glyph_index(ch).is_some()
}

/// Whether any string in the IR has a character the emoji font would draw.
/// Scans every string, not only runs that `text_font_segments` tags, because
/// the embedded font is also the PDF coverage fallback for other runs.
/// Image payloads are skipped: base64 is ASCII and can be megabytes.
fn ir_needs_emoji_font(ir: &PrintDocument) -> bool {
    ir_needs_font(ir, uses_emoji_font)
}

fn ir_needs_font(ir: &PrintDocument, covers: fn(char) -> bool) -> bool {
    fn walk(value: &serde_json::Value, covers: fn(char) -> bool) -> bool {
        match value {
            serde_json::Value::String(s) => s.chars().any(covers),
            serde_json::Value::Array(items) => items.iter().any(|v| walk(v, covers)),
            serde_json::Value::Object(map) => {
                // TeX commands and MathML numeric entities carry no literal
                // glyph. Inspect the converted equation as well as raw text.
                if map.get("kind").and_then(|v| v.as_str()) == Some("math") {
                    let converted = match map.get("mathml").and_then(|v| v.as_str()) {
                        Some(mathml) => equation_from_mathml(mathml),
                        None => equation_from_latex(map.get("tex").and_then(|v| v.as_str()).unwrap_or("")),
                    };
                    if let Ok(converted) = converted {
                        if let Ok(xml) = OfficeMath::inline(converted.value.expressions).to_xml() {
                            if String::from_utf8_lossy(&xml).chars().any(covers) { return true; }
                        }
                    }
                }
                map.iter().any(|(key, v)| !matches!(key.as_str(), "data" | "html" | "css" | "presentation") && walk(v, covers))
            }
            _ => false,
        }
    }
    // Serialization cannot fail for plain data. If it ever did, embedding is the safe side.
    serde_json::to_value(ir).map_or(true, |value| walk(&value, covers))
}

fn text_font_segments(text: &str) -> Vec<(&str, &str)> {
    let face = emoji_face();
    let mut segments: Vec<(&str, &str)> = Vec::new();
    let mut start = 0;
    for (offset, grapheme) in text.grapheme_indices(true) {
        let font = if grapheme.chars().any(|ch| ch > '\u{7f}' && face.glyph_index(ch).is_some()) {
            "Noto Emoji"
        } else if grapheme.chars().any(uses_symbol_font) {
            "Noto Sans Symbols 2"
        } else {
            t::FONT_BODY
        };
        if let Some((segment, previous)) = segments.last_mut() {
            if *previous == font {
                *segment = &text[start..offset + grapheme.len()];
                continue;
            }
        }
        start = offset;
        segments.push((grapheme, font));
    }
    if segments.is_empty() { segments.push((text, t::FONT_BODY)); }
    segments
}

fn styled_runs(p: &mut Paragraph<'_>, text: &str, style: &RunStyle, mut decorate: impl FnMut(&mut rdocx::Run<'_>, bool)) {
    for (segment, font) in text_font_segments(text) {
        let mut run = p.add_run(segment);
        run.set_font(font);
        run.set_size(style.size);
        run.set_color(&style.color);
        if style.bold { run.set_bold(true); }
        if style.italic { run.set_italic(true); }
        decorate(&mut run, font != t::FONT_BODY);
    }
}

fn styled_run(p: &mut Paragraph<'_>, text: &str, style: &RunStyle) {
    styled_runs(p, text, style, |_, _| {});
}

/// `line_mm` is the width of the paragraph's lines; a blank never prints longer than one of them.
fn write_inlines(ctx: &mut Ctx, p: &mut Paragraph<'_>, inlines: &[Inline], base: &RunStyle, line_mm: f64) {
    write_inlines_inner(ctx, p, inlines, base, line_mm);
    // The layout engine sizes an equation from the run that follows it (or
    // the paragraph mark, which carries no size here). A trailing empty run
    // in the base style keeps math-only cells and math-final paragraphs at
    // the paragraph's text size.
    if matches!(inlines.last(), Some(Inline::Math { .. })) {
        styled_run(p, "", base);
    }
}

/// Underscores that fit one line of `line_mm`. A longer run has no break point and would
/// run on through the neighbouring column or off the paper.
fn blank_chars(width: u32, size_pt: f64, line_mm: f64) -> usize {
    let fits = (line_mm * 72.0 / 25.4 / (size_pt * t::UNDERSCORE_EM)).floor();
    (width.max(3) as usize).min((fits as usize).max(3))
}

fn write_inlines_inner(ctx: &mut Ctx, p: &mut Paragraph<'_>, inlines: &[Inline], base: &RunStyle, line_mm: f64) {
    for inline in inlines {
        match inline {
            Inline::Text { text, bold, italic, underline, strike, code, sup, sub, tone, color, highlight } => {
                let mut style = base.clone();
                let fill = highlight.as_deref().and_then(token_color);
                if let Some(bold) = bold { style.bold = *bold; }
                if let Some(italic) = italic { style.italic = *italic; }
                if let Some(tone) = tone {
                    if *tone != Tone::Default {
                        style.color = ctx.tone_color(*tone);
                    }
                }
                if let Some(color) = color.as_deref().and_then(token_color) { style.color = color; }
                styled_runs(p, text, &style, |run, emoji| {
                    if code.unwrap_or(false) {
                        if !emoji { run.set_font(t::FONT_MONO); }
                        run.set_size(style.size - 1.0);
                    }
                    if underline.unwrap_or(false) {
                        run.set_underline(true);
                    }
                    if strike.unwrap_or(false) {
                        run.set_strike(true);
                    }
                    if sup.unwrap_or(false) {
                        run.set_superscript();
                    }
                    if sub.unwrap_or(false) {
                        run.set_subscript();
                    }
                    if let Some(fill) = &fill {
                        run.set_highlight(fill);
                    }
                });
            }
            Inline::Html { fallback, .. } => write_inlines(ctx, p, fallback, base, line_mm),
            Inline::Math { tex, mathml } => write_math(ctx, p, tex, mathml.as_deref(), base),
            Inline::Break => p.add_line_break(),
            Inline::Blank { width, answer, reveal } => {
                let revealed = reveal.unwrap_or(false);
                match (revealed, answer.as_deref()) {
                    (true, Some(ans)) if !ans.is_empty() => {
                        let style = base.clone().bold().color(t::ANSWER);
                        styled_runs(p, ans, &style, |run, _| { run.set_underline_style(UnderlineStyle::Single); });
                    }
                    _ => {
                        let line = "_".repeat(blank_chars(*width, base.size, line_mm));
                        let style = base.clone().color(t::BLANK_LINE);
                        styled_run(p, &line, &style);
                    }
                }
            }
            Inline::Check { shape, checked } => write_check(p, shape.unwrap_or_default(), checked.unwrap_or(false), base),
            Inline::Link { href, text } => {
                let rel = ctx.links.get(href).cloned();
                let label = if text.is_empty() { href } else { text };
                match rel {
                    Some(rel_id) => {
                        for (segment, font) in text_font_segments(label) {
                            let mut run = p.add_hyperlink(segment, &rel_id);
                            run.set_font(font);
                            run.set_size(base.size);
                            run.set_color(&ctx.accent);
                            run.set_underline(true);
                        }
                    }
                    None => {
                        let style = base.clone().color(&ctx.accent);
                        styled_run(p, label, &style);
                    }
                }
            }
        }
    }
}

/// Ballot box and circle from the bundled Noto Sans Symbols 2 subset: one
/// design and stroke for both, a box about the height of a capital.
fn check_glyph(shape: CheckShape, checked: bool) -> &'static str {
    match (shape, checked) {
        (CheckShape::Circle, false) => "\u{25CB}",
        (CheckShape::Circle, true) => "\u{25C9}",
        (CheckShape::Square, false) => "\u{2610}",
        (CheckShape::Square, true) => "\u{2611}",
    }
}

/// A tick target a pen can find, a little larger than the text beside it.
fn write_check(p: &mut Paragraph<'_>, shape: CheckShape, checked: bool, base: &RunStyle) {
    let mut run = p.add_run(check_glyph(shape, checked));
    run.set_font(SYMBOL_FAMILY);
    run.set_size((base.size * t::CHECK_SCALE * 2.0).round() / 2.0);
    run.set_color(if checked { t::ANSWER } else { t::CHECK_INK });
}

/// Whether the IR draws a tick target, which needs the symbol face embedded.
fn ir_has_checks(blocks: &[Block]) -> bool {
    fn inlines(items: &[Inline]) -> bool {
        items.iter().any(|inline| match inline {
            Inline::Check { .. } => true,
            Inline::Html { fallback, .. } => inlines(fallback),
            _ => false,
        })
    }
    blocks.iter().any(|block| match block {
        Block::Options { marker, items, .. } => {
            matches!(marker, Some(OptionMarker::Circle | OptionMarker::Square)) || items.iter().any(|item| inlines(&item.content))
        }
        Block::Paragraph { content, trailing, .. } => inlines(content) || trailing.as_deref().is_some_and(inlines),
        Block::Heading { content, .. } => inlines(content),
        Block::Task { prompt, blocks, .. } => inlines(prompt) || ir_has_checks(blocks),
        Block::List { items, .. } => items.iter().any(|item| inlines(&item.content) || item.children.as_deref().is_some_and(ir_has_checks)),
        Block::Table { rows, .. } => rows.iter().flatten().any(|cell| ir_has_checks(&cell.blocks)),
        Block::Panel { blocks, .. } | Block::Html { fallback: blocks, .. } => ir_has_checks(blocks),
        Block::Facts { rows } => rows.iter().any(|row| ir_has_checks(&row.blocks)),
        Block::Cards { items, .. } => items.iter().any(|card| card.parts.iter().any(|part| ir_has_checks(&part.blocks))),
        _ => false,
    })
}

/// Keep supported equations editable. Preserve unsupported expressions as text
/// rather than dropping content or failing the rest of the document.
fn write_math(ctx: &mut Ctx, p: &mut Paragraph<'_>, tex: &str, mathml: Option<&str>, style: &RunStyle) {
    let converted = match mathml {
        Some(mathml) => equation_from_mathml(mathml),
        None => equation_from_latex(tex),
    };
    let reason = match converted {
        Ok(result) if result.diagnostics.is_empty() => {
            let mut om = OfficeMath::inline(result.value.expressions);
            let half_points = HalfPoint::from_pt(style.size);
            let math_r_pr = RunProperties {
                font_ascii: Some(t::FONT_MATH.to_string()),
                font_hansi: Some(t::FONT_MATH.to_string()),
                font_cs: Some(t::FONT_MATH.to_string()),
                sz: Some(half_points),
                sz_cs: Some(half_points),
                color: (!style.color.is_empty()).then(|| style.color.clone()),
                ..RunProperties::default()
            };
            om.apply_run_properties(&math_r_pr);
            // The layout preflight rejects missing math glyphs for both PDF
            // and Word. Catch them per formula so one symbol cannot abort
            // an otherwise printable document.
            match preflight_math(&om) {
                Err(reason) => reason,
                Ok(_) => match p.add_equation(om) {
                    Ok(_) => {
                        // Set paragraph mark size so Word's paragraph-level equation
                        // size inheritance matches surrounding text in headings, leads,
                        // tables, and body.
                        p.mark().set_size(style.size);
                        return;
                    }
                    Err(e) => format!("could not insert equation: {e}"),
                },
            }
        }
        Ok(result) => result.diagnostics.iter()
            .map(|d| format!("{}: {}", d.path, d.message))
            .collect::<Vec<_>>().join("; "),
        Err(e) => format!("unsupported formula: {e}"),
    };
    ctx.warnings.push(format!("Formula `{tex}` exported as plain text: {reason}"));
    styled_run(p, tex, style);
}

/// Equation preflight results by OMML. A result depends only on the
/// equation, so repeated equations need one native layout preflight, also
/// across documents: a page counter lays out the same sheet again after each
/// setting change. Bounded for long-lived counters.
fn math_checks() -> std::sync::MutexGuard<'static, HashMap<Vec<u8>, Result<(), String>>> {
    static CHECKS: std::sync::OnceLock<std::sync::Mutex<HashMap<Vec<u8>, Result<(), String>>>> = std::sync::OnceLock::new();
    CHECKS.get_or_init(Default::default).lock().unwrap_or_else(std::sync::PoisonError::into_inner)
}
const MATH_CHECKS_MAX: usize = 4096;

fn preflight_math(equation: &OfficeMath) -> Result<(), String> {
    let xml = equation.to_xml().map_err(|e| format!("inspect equation: {e}"))?;
    if let Some(result) = math_checks().get(&xml) { return result.clone(); }
    let result = (|| {
        // Use the actual layout engine, including its font selection and
        // geometric accents. A cmap-only check would reject drawable vectors
        // and miss runs that need several different fallback faces.
        let mut probe = Document::new();
        let mut math_props = MathProperties::new();
        math_props.math_font = Some(t::FONT_MATH.to_string());
        probe.set_math_properties(math_props)
            .map_err(|e| format!("preflight math properties: {e}"))?;
        let source = String::from_utf8_lossy(&xml);
        if source.chars().any(uses_emoji_font) { embed_emoji_font(&mut probe)?; }
        if source.chars().any(uses_symbol_font) {
            embed_fallback_font(&mut probe, "Noto Sans Symbols 2", SYMBOL_FONT,
                "{E56D79CF-7D91-47E4-9802-B4E5C65EBE69}", "Noto Sans Symbols 2")?;
        }
        probe.add_paragraph("").add_equation(equation.clone())
            .map_err(|e| format!("preflight equation: {e}"))?;
        let layout = probe.layout().map_err(|e| format!("preflight equation: {e}"))?;
        let errors: Vec<_> = layout.layout.diagnostics.iter()
            .filter(|d| d.message.contains("OfficeMath"))
            .map(|d| d.message.as_str()).collect();
        if errors.is_empty() { Ok(()) } else { Err(errors.join("; ")) }
    })();
    let mut checks = math_checks();
    if checks.len() >= MATH_CHECKS_MAX { checks.clear(); }
    checks.insert(xml, result.clone());
    result
}

/// Real `<w:tab/>` (a literal tab inside `<w:t>` renders as a missing glyph).
fn tab(p: &mut Paragraph<'_>, style: &RunStyle) {
    styled_runs(p, "", style, |run, _| { run.add_tab(); });
}

fn set_align(p: &mut Paragraph<'_>, align: Option<Align>) {
    if let Some(a) = align {
        p.set_alignment(match a {
            Align::Left => Alignment::Left,
            Align::Center => Alignment::Center,
            Align::Right => Alignment::Right,
            Align::Justify => Alignment::Justify,
        });
    }
}

fn spacing(p: &mut Paragraph<'_>, before_pt: f64, after_pt: f64) {
    spacing_sized(p, before_pt, after_pt, t::PT_BODY, t::LINE_MULTIPLE);
}

fn spacing_sized(p: &mut Paragraph<'_>, before_pt: f64, after_pt: f64, size_pt: f64, multiple: f64) {
    p.set_space_before(Length::pt(before_pt));
    p.set_space_after(Length::pt(after_pt));
    p.set_line_spacing_at_least(t::line_pitch_pt(size_pt, multiple));
}

/// A near-invisible paragraph used to separate tables from following text.
fn gap<S: Sink>(sink: &mut S, pt: f64) {
    let mut p = sink.para();
    p.set_space_before(Length::pt(0.0));
    p.set_space_after(Length::pt(0.0));
    p.set_line_spacing(pt);
    let mut run = p.add_run("");
    run.set_size(pt.max(1.0));
    run.set_font(t::FONT_BODY);
}

/// The gap under a table has nothing to separate when a page break or the end of the document
/// follows. Word needs the paragraph after a final table, so it stays with next to no height:
/// under a table that fills the page it would otherwise open an empty one.
fn flatten_gaps_before_page_ends(doc: &mut Document) {
    const FLAT_PT: f64 = 0.05;
    const MAX_GAP_PT: f64 = 6.0;
    let mut flat = Vec::new();
    let mut gaps = Vec::new();
    let mut index = 0;
    for item in doc.body_content() {
        let BodyContentRef::Paragraph(p) = item else {
            gaps.clear();
            continue;
        };
        if p.is_page_break_before() {
            flat.append(&mut gaps);
        } else if p.text().is_empty() && !p.has_borders() && p.line_spacing().is_some_and(|line| line.to_pt() <= MAX_GAP_PT) {
            gaps.push(index);
        } else {
            gaps.clear();
        }
        index += 1;
    }
    flat.append(&mut gaps);
    for index in flat {
        if let Some(mut p) = doc.paragraph_mut(index) {
            p.set_line_spacing(FLAT_PT);
        }
    }
}

// ---------------------------------------------------------------------------
// Blocks
// ---------------------------------------------------------------------------

fn render_blocks<S: Sink>(sink: &mut S, ctx: &mut Ctx, frame: &Frame, blocks: &[Block]) {
    for block in blocks {
        render_block(sink, ctx, frame, block);
    }
}

fn render_block<S: Sink>(sink: &mut S, ctx: &mut Ctx, frame: &Frame, block: &Block) {
    match block {
        Block::Heading { level, content, kicker, meta, page_break_before } => {
            render_heading(sink, ctx, frame, *level, content, kicker.as_deref(), meta.as_deref(), page_break_before.unwrap_or(false));
        }
        Block::Paragraph { content, style, align, trailing, indent, keep_with_next } => {
            let style = style.unwrap_or_default();
            if style == ParagraphStyle::Code {
                render_code(sink, frame, content, keep_with_next.unwrap_or(false));
                return;
            }
            let extra_indent = indent.unwrap_or(0) as f64 * t::LIST_INDENT_MM;
            let f = frame.indented(extra_indent);
            let mut p = sink.para();
            apply_paragraph_style(&mut p, &f, style);
            set_align(&mut p, *align);
            if keep_with_next.unwrap_or(false) {
                p.set_keep_with_next(true);
            }
            let run_style = run_style_for(style);
            if style == ParagraphStyle::Label {
                let upper: Vec<Inline> = content.iter().map(uppercase_inline).collect();
                write_inlines(ctx, &mut p, &upper, &run_style, f.inner_width());
            } else {
                write_inlines(ctx, &mut p, content, &run_style, f.inner_width());
            }
            if let Some(tr) = trailing {
                if !tr.is_empty() {
                    p.set_add_tab_stop(TabAlignment::Right, Length::mm(f.width));
                    tab(&mut p, &run_style);
                    write_inlines(ctx, &mut p, tr, &run_style.clone().with_size(t::PT_META), f.inner_width());
                }
            }
        }
        Block::List { ordered, items, tight } => {
            render_list(sink, ctx, frame, *ordered, items, tight.unwrap_or(false));
        }
        Block::Table { rows, columns, header_rows, style, dense } => {
            render_table(sink, ctx, frame, rows, columns.as_deref(), header_rows.unwrap_or(0) as usize, style.unwrap_or_default(), dense.unwrap_or(false));
        }
        Block::Panel { variant, label, blocks } => render_panel(sink, ctx, frame, *variant, label.as_deref(), blocks),
        Block::Html { fallback, .. } => render_blocks(sink, ctx, frame, fallback),
        Block::Image { image, align } => render_image(sink, ctx, frame, image, *align, None),
        Block::Gallery { images } => render_gallery(sink, ctx, frame, images),
        Block::Facts { rows } => render_facts(sink, ctx, frame, rows),
        Block::Rule { tone } => {
            let accent = matches!(tone, Some(crate::ir::RuleTone::Accent));
            let mut p = sink.para();
            p.set_space_before(Length::pt(2.0));
            p.set_space_after(Length::pt(6.0));
            p.set_line_spacing(2.0);
            if frame.indent > 0.0 {
                p.set_indent_left(Length::mm(frame.indent));
            }
            let (sz, color) = if accent { (12, ctx.accent.clone()) } else { (6, t::RULE.to_string()) };
            p.set_border_bottom(BorderStyle::Single, sz, &color);
            let mut r = p.add_run("");
            r.set_size(2.0);
        }
        Block::Spacer { height_mm } => {
            let mut p = sink.para();
            p.set_space_before(Length::pt(0.0));
            p.set_space_after(Length::pt(0.0));
            p.set_line_spacing(height_mm * 72.0 / 25.4);
            let mut r = p.add_run("");
            r.set_size(2.0);
        }
        Block::PageBreak => {
            let mut p = sink.para();
            p.set_page_break_before(true);
            p.set_space_before(Length::pt(0.0));
            p.set_space_after(Length::pt(0.0));
            p.set_line_spacing(1.0);
            let mut r = p.add_run("");
            r.set_size(1.0);
        }
        Block::AnswerLines { lines } => {
            for i in 0..*lines {
                let mut p = sink.para();
                p.set_space_before(Length::pt(if i == 0 { 2.0 } else { 0.0 }));
                p.set_space_after(Length::pt(0.0));
                p.set_line_spacing(8.0 * 72.0 / 25.4);
                if frame.indent > 0.0 {
                    p.set_indent_left(Length::mm(frame.indent));
                }
                p.set_border_bottom(BorderStyle::Dotted, 6, t::BLANK_LINE);
                // Word (and rdocx's layout) merges consecutive paragraphs with identical
                // borders into one group that only draws its bottom edge, so N lines printed
                // as one rule. The between edge rules every line inside the group.
                p.set_border(ParagraphBorderEdge::Between, BorderStyle::Dotted, 6, t::BLANK_LINE);
                let mut r = p.add_run("");
                r.set_size(t::PT_BODY);
                r.set_font(t::FONT_BODY);
            }
            gap(sink, 3.0);
        }
        Block::AnswerBox { height_mm } => {
            let w = frame.inner_width();
            let mut table = sink.table(1, 1);
            table.set_width(Length::mm(w));
            table.set_layout_fixed();
            table.set_column_width(0, Length::mm(w));
            if frame.indent > 0.0 {
                table.set_indent(Length::mm(frame.indent));
            }
            table.set_borders(BorderStyle::Single, 6, t::BLANK_LINE);
            if let Some(mut row) = table.row(0) {
                row.set_height_exact(Length::mm(*height_mm));
            }
            gap(sink, 4.0);
        }
        Block::Fields { items } => render_fields(sink, frame, items),
        Block::Task { number, points, prompt, blocks } => render_task(sink, ctx, frame, *number, points.as_deref(), prompt, blocks),
        Block::Options { columns, items, reveal, marker } => render_options(sink, ctx, frame, *columns, items, reveal.unwrap_or(false), marker.unwrap_or_default()),
        Block::Cards { columns, height_mm, cut, items } => render_cards(sink, ctx, frame, *columns, *height_mm, cut.unwrap_or(false), items),
        Block::Grid { rows, row_labels, cell_mm, align } => render_grid(sink, ctx, frame, rows, row_labels.as_deref(), *cell_mm, *align),
    }
}

/// Code is a paragraph with literal OOXML controls, not a bold task prompt.
/// Normal line wrapping and paragraph pagination let long snippets span pages.
fn render_code<S: Sink>(sink: &mut S, frame: &Frame, content: &[Inline], keep: bool) {
    // Retain token boundaries: flattening these runs discards Shiki colours.
    let mut tokens: Vec<(String, &Inline)> = content.iter().map(|inline| {
        let text = match inline {
            Inline::Html { fallback, .. } => inline_plain_text(fallback),
            Inline::Text { text, .. } | Inline::Link { text, .. } => text.clone(),
            Inline::Break => "\n".to_string(),
            Inline::Math { tex, .. } => tex.clone(),
            Inline::Blank { width, answer, reveal } => {
                if reveal.unwrap_or(false) { answer.clone().unwrap_or_default() }
                else { "_".repeat((*width).min(120) as usize) }
            }
            Inline::Check { shape, checked } => check_glyph(shape.unwrap_or_default(), checked.unwrap_or(false)).to_string(),
        };
        (text.replace("\r\n", "\n").replace('\r', "\n"), inline)
    }).collect();
    // Remove the fence's terminating newline, including a separate break token.
    if let Some((text, _)) = tokens.iter_mut().rev().find(|(text, _)| !text.is_empty()) {
        if text.ends_with('\n') { text.pop(); }
    }
    let mut column = 0;
    let mut lines = 1;
    for (text, _) in &mut tokens {
        let mut expanded = String::new();
        for ch in text.chars() {
            if ch == '\t' {
                let spaces = 4 - column % 4;
                expanded.extend(std::iter::repeat_n(' ', spaces));
                column += spaces;
            } else {
                expanded.push(ch);
                if ch == '\n' { column = 0; lines += 1; }
                else { column += 1; }
            }
        }
        *text = expanded;
    }
    let mut p = sink.para();
    spacing_sized(&mut p, 6.0, 6.0, t::PT_BODY - 1.0, 1.0);
    p.set_indent_left(Length::mm(frame.indent + 3.0));
    p.set_indent_right(Length::mm(3.0));
    p.set_shading(t::SOFT);
    p.set_border_all(BorderStyle::Single, 4, t::RULE);
    p.set_keep_together(lines <= 12);
    p.set_keep_with_next(keep);
    for (text, inline) in tokens {
        if text.is_empty() { continue; }
        let mut run = p.add_code_run(&text);
        run.set_font(t::FONT_MONO);
        run.set_size(t::PT_BODY - 1.0);
        run.set_color(t::INK);
        if let Inline::Text { color, bold, italic, underline, strike, .. } = inline {
            if let Some(color) = color.as_deref().and_then(token_color) { run.set_color(&color); }
            run.set_bold(bold.unwrap_or(false));
            run.set_italic(italic.unwrap_or(false));
            run.set_underline(underline.unwrap_or(false));
            run.set_strike(strike.unwrap_or(false));
        }
    }
}

fn token_color(value: &str) -> Option<String> {
    let hex = value.trim().trim_start_matches('#');
    (hex.len() == 6 && hex.bytes().all(|b| b.is_ascii_hexdigit())).then(|| hex.to_ascii_uppercase())
}

// ---------------------------------------------------------------------------
// Cut-out cards
// ---------------------------------------------------------------------------

/// Card sheets: `columns` cards per table row, every card in a row sharing a
/// height so the sheet cuts cleanly. Parts of one card stack as table rows so
/// the border between them is the cut line between the halves. The table has
/// no borders of its own — each card cell frames itself — so trailing empty
/// cells of a short final row stay blank paper.
fn render_cards<S: Sink>(sink: &mut S, ctx: &mut Ctx, frame: &Frame, columns: u8, height_mm: Option<f64>, cut: bool, items: &[CardItem]) {
    if items.is_empty() {
        return;
    }
    let cols = (columns.max(1) as usize).min(6);
    let total = frame.inner_width();
    let gutter = if cut { 0.0 } else { 3.0 };
    let col_w = (total - gutter * (cols as f64 - 1.0)) / cols as f64;
    let pad_h = 2.6;
    let pad_v = 2.0;
    let (style, sz, color) = if cut { (BorderStyle::Dashed, 6, t::MUTED) } else { (BorderStyle::Single, 8, ctx.accent.as_str()) };
    let color = color.to_string();
    // A word bank stays with the rest of its short task. A sheet of tall cards fills a good
    // part of a page on its own and breaks between rows instead.
    let keep = if items.len().div_ceil(cols) as f64 * height_mm.unwrap_or(10.0) <= t::KEEP_CARDS_MM { ctx.keep } else { Keep::Off };

    // Word needs a paragraph after every table in a cell, which would hold the rows of a cut
    // sheet apart there, so it is one table. On the page each row is its own.
    let per_table = if cut && S::IS_CELL { items.len() } else { cols };
    for (table_index, chunk) in items.chunks(per_table).enumerate() {
        let parts = chunk.iter().map(|c| c.parts.len().max(1)).max().unwrap_or(1);
        let table_rows = chunk.len().div_ceil(cols) * parts;
        // Solid frames get a gutter column between cards; cut sheets share edges.
        let grid_cols = if cut { cols } else { cols * 2 - 1 };
        let mut table = sink.table(table_rows, grid_cols);
        table.set_width(Length::mm(total));
        table.set_layout_fixed();
        if frame.indent > 0.0 {
            table.set_indent(Length::mm(frame.indent));
        }
        for g in 0..grid_cols {
            let w = if !cut && g % 2 == 1 { gutter } else { col_w };
            table.set_column_width(g, Length::mm(w));
        }
        table.set_borders(BorderStyle::None, 0, "auto");
        table.set_cell_margins(Length::mm(pad_v), Length::mm(pad_h), Length::mm(pad_v), Length::mm(pad_h));
        let part_h = height_mm.map(|h| h / parts as f64);
        for r in 0..table_rows {
            if let Some(mut row) = table.row(r) {
                row.set_cant_split();
                if let Some(h) = part_h {
                    row.set_height(Length::mm(h));
                }
            }
        }
        for (ci, card) in chunk.iter().enumerate() {
            let (first, ci) = (ci / cols * parts, ci % cols);
            let g = if cut { ci } else { ci * 2 };
            for r in 0..parts {
                let Some(mut cell) = table.cell(first + r, g) else { continue };
                cell.set_width(Length::mm(col_w));
                cell.set_borders(style, sz, &color);
                cell.set_vertical_alignment(VerticalAlignment::Center);
                let inner = Frame::new(col_w - 2.0 * pad_h);
                let before = cell.paragraph_count();
                if r == 0 {
                    if let Some(badge) = card.badge.as_deref().filter(|b| !b.trim().is_empty()) {
                        let mut p = cell.para();
                        spacing(&mut p, 0.0, 1.0);
                        p.set_alignment(Alignment::Right);
                        styled_run(&mut p, badge, &RunStyle::body().with_size(t::PT_LABEL).color(t::MUTED));
                    }
                }
                if let Some(part) = card.parts.get(r) {
                    render_cell_blocks(&mut cell, ctx, &inner, &part.blocks, false, Some(Align::Center));
                }
                if cell.paragraph_count() > before {
                    cell.remove_first_empty_paragraph();
                }
            }
        }
        // A page break between two card rows is fine; between the halves of
        // one card it is not, so chain the part rows with keep-with-next.
        let last_table = (table_index + 1) * per_table >= items.len();
        for r in 0..table_rows {
            let within_card = (r + 1) % parts != 0;
            let in_chain = match keep {
                Keep::Off => false,
                Keep::All => true,
                Keep::ExceptLast => !last_table || r + 1 < table_rows,
            };
            if within_card || in_chain {
                keep_table_row(&mut table, r, grid_cols);
            }
        }
        gap(sink, if cut { 0.0 } else { 3.0 });
    }
    gap(sink, 4.0);
}

// ---------------------------------------------------------------------------
// Letter grid
// ---------------------------------------------------------------------------

/// Square letter grid. Squares frame themselves (table borders off) so `null`
/// gaps stay blank paper; the optional label column sits left of the grid.
fn render_grid<S: Sink>(sink: &mut S, ctx: &mut Ctx, frame: &Frame, rows: &[Vec<Option<GridCell>>], row_labels: Option<&[String]>, cell_mm: Option<f64>, align: Option<GridAlign>) {
    let width = rows.iter().map(|r| r.len()).max().unwrap_or(0);
    if width == 0 || rows.is_empty() {
        return;
    }
    let total = frame.inner_width();
    let has_labels = row_labels.map(|l| l.iter().any(|s| !s.trim().is_empty())).unwrap_or(false);
    let label_w = if has_labels { 9.0 } else { 0.0 };
    let fit = (total - label_w) / width as f64;
    let cell = cell_mm.unwrap_or_else(|| fit.clamp(5.0, 9.0)).min(fit);
    let grid_w = label_w + cell * width as f64;
    let indent = match align.unwrap_or(GridAlign::Left) {
        GridAlign::Left => frame.indent,
        GridAlign::Center => frame.indent + ((total - grid_w) / 2.0).max(0.0),
    };
    let cols = width + usize::from(has_labels);
    let letter_pt = (cell * 72.0 / 25.4 * 0.55).clamp(7.0, 14.0);

    let mut table = sink.table(rows.len(), cols);
    table.set_width(Length::mm(grid_w));
    table.set_layout_fixed();
    if indent > 0.0 {
        table.set_indent(Length::mm(indent));
    }
    if has_labels {
        table.set_column_width(0, Length::mm(label_w));
    }
    for c in 0..width {
        table.set_column_width(c + usize::from(has_labels), Length::mm(cell));
    }
    table.set_borders(BorderStyle::None, 0, "auto");
    table.set_cell_margins(Length::mm(0.0), Length::mm(0.4), Length::mm(0.0), Length::mm(0.4));

    for (ri, row) in rows.iter().enumerate() {
        if let Some(mut tr) = table.row(ri) {
            tr.set_height_exact(Length::mm(cell));
            tr.set_cant_split();
        }
        if has_labels {
            if let Some(mut tc) = table.cell(ri, 0) {
                tc.set_width(Length::mm(label_w));
                tc.set_vertical_alignment(VerticalAlignment::Center);
                let mut p = tc.paragraph_mut(0).expect("fresh cell has a paragraph");
                spacing(&mut p, 0.0, 0.0);
                p.set_alignment(Alignment::Right);
                p.set_indent_right(Length::mm(1.2));
                let label = row_labels.and_then(|l| l.get(ri)).map(String::as_str).unwrap_or("");
                styled_run(&mut p, label, &RunStyle::body().with_size(t::PT_SMALL).color(t::MUTED));
            }
        }
        for (ci, square) in row.iter().enumerate() {
            let Some(mut tc) = table.cell(ri, ci + usize::from(has_labels)) else { continue };
            tc.set_width(Length::mm(cell));
            tc.set_vertical_alignment(VerticalAlignment::Center);
            let Some(square) = square else { continue };
            let blocked = square.blocked.unwrap_or(false);
            let mark = square.mark.unwrap_or(false);
            tc.set_borders(BorderStyle::Single, 6, if mark { ctx.accent.as_str() } else { t::MUTED });
            if blocked {
                tc.set_shading(t::INK);
            } else if mark {
                tc.set_shading(t::SOFT);
            }
            let mut p = tc.paragraph_mut(0).expect("fresh cell has a paragraph");
            spacing(&mut p, 0.0, 0.0);
            p.set_alignment(Alignment::Center);
            let ch = square.char.as_deref().unwrap_or("").trim();
            let style = if mark { RunStyle::body().with_size(letter_pt).bold().color(&ctx.accent) } else { RunStyle::body().with_size(letter_pt).bold() };
            // An empty run still sizes the line so blank squares keep the row pitch.
            styled_run(&mut p, ch, &style);
        }
    }
    gap(sink, 4.0);
}

fn uppercase_inline(inline: &Inline) -> Inline {
    match inline {
        Inline::Text { text, bold, italic, underline, strike, code, sup, sub, tone, color, highlight } => Inline::Text {
            text: text.to_uppercase(),
            bold: *bold,
            italic: *italic,
            underline: *underline,
            strike: *strike,
            code: *code,
            sup: *sup,
            sub: *sub,
            tone: *tone,
            color: color.clone(),
            highlight: highlight.clone(),
        },
        other => other.clone(),
    }
}

fn run_style_for(style: ParagraphStyle) -> RunStyle {
    match style {
        ParagraphStyle::Code => RunStyle::body().with_size(t::PT_BODY - 1.0),
        ParagraphStyle::Body => RunStyle::body(),
        ParagraphStyle::Lead => RunStyle::body().with_size(t::PT_LEAD),
        ParagraphStyle::Small => RunStyle::body().with_size(t::PT_SMALL),
        ParagraphStyle::Caption => RunStyle::body().with_size(t::PT_CAPTION).italic().color(t::MUTED),
        ParagraphStyle::Label => RunStyle::body().with_size(t::PT_LABEL).bold().color(t::MUTED),
    }
}

fn apply_paragraph_style(p: &mut Paragraph<'_>, frame: &Frame, style: ParagraphStyle) {
    let size = run_style_for(style).size;
    match style {
        ParagraphStyle::Code => spacing_sized(p, 6.0, 6.0, size, 1.0),
        ParagraphStyle::Body => spacing_sized(p, 0.0, 4.0, size, t::LINE_MULTIPLE),
        ParagraphStyle::Lead => spacing_sized(p, 0.0, 6.0, size, t::LINE_MULTIPLE),
        ParagraphStyle::Small => spacing_sized(p, 0.0, 3.0, size, t::LINE_MULTIPLE),
        ParagraphStyle::Caption => {
            spacing_sized(p, 2.0, 6.0, size, t::LINE_MULTIPLE);
            p.set_alignment(Alignment::Center);
        }
        ParagraphStyle::Label => spacing_sized(p, 0.0, 1.0, size, 1.0),
    }
    if frame.indent > 0.0 {
        p.set_indent_left(Length::mm(frame.indent));
    }
}

// ---------------------------------------------------------------------------
// Headings
// ---------------------------------------------------------------------------

#[allow(clippy::too_many_arguments)]
fn render_heading<S: Sink>(
    sink: &mut S,
    ctx: &mut Ctx,
    frame: &Frame,
    level: u8,
    content: &[Inline],
    kicker: Option<&str>,
    meta: Option<&str>,
    page_break_before: bool,
) {
    let mut first = true;
    if let Some(kicker) = kicker.filter(|k| !k.trim().is_empty()) {
        let mut p = sink.para();
        if page_break_before {
            p.set_page_break_before(true);
        }
        first = false;
        spacing(&mut p, 0.0, 1.0);
        p.set_keep_with_next(true);
        if frame.indent > 0.0 {
            p.set_indent_left(Length::mm(frame.indent));
        }
        let style = RunStyle::body().with_size(t::PT_KICKER).bold().color(t::MUTED);
        styled_runs(&mut p, &kicker.to_uppercase(), &style, |run, _| { run.set_character_spacing(Length::pt(0.8)); });
    }

    let mut p = sink.para();
    if first && page_break_before {
        p.set_page_break_before(true);
    }
    p.set_keep_with_next(true);
    p.set_keep_together(true);
    if frame.indent > 0.0 {
        p.set_indent_left(Length::mm(frame.indent));
    }
    let style = match level {
        1 => {
            p.set_space_before(Length::pt(0.0));
            p.set_space_after(Length::pt(6.0));
            p.set_line_spacing_at_least(t::line_pitch_pt(t::PT_H1, 1.0));
            RunStyle::body().with_size(t::PT_H1).bold()
        }
        2 => {
            p.set_space_before(Length::pt(if kicker.is_some() { 0.0 } else { 14.0 }));
            p.set_space_after(Length::pt(4.0));
            p.set_line_spacing_at_least(t::line_pitch_pt(t::PT_H2, 1.0));
            p.set_border_bottom(BorderStyle::Single, 4, t::RULE);
            RunStyle::body().with_size(t::PT_H2).bold().color(&ctx.accent)
        }
        _ => {
            p.set_space_before(Length::pt(9.0));
            p.set_space_after(Length::pt(2.5));
            p.set_line_spacing_at_least(t::line_pitch_pt(t::PT_H3, 1.0));
            RunStyle::body().with_size(t::PT_H3).bold()
        }
    };
    write_inlines(ctx, &mut p, content, &style, frame.inner_width());
    if let Some(meta) = meta.filter(|m| !m.trim().is_empty()) {
        p.set_add_tab_stop(TabAlignment::Right, Length::mm(frame.width));
        tab(&mut p, &style);
        let meta_style = RunStyle::body().with_size(if level == 1 { t::PT_BODY } else { t::PT_META }).color(t::MUTED);
        styled_run(&mut p, meta, &meta_style);
    }
}

// ---------------------------------------------------------------------------
// Lists
// ---------------------------------------------------------------------------

fn render_list<S: Sink>(sink: &mut S, ctx: &mut Ctx, frame: &Frame, ordered: bool, items: &[ListItem], tight: bool) {
    let gutter = t::LIST_INDENT_MM;
    for (idx, item) in items.iter().enumerate() {
        let marker = if ordered {
            ordered_marker(frame.list_depth, item.number.unwrap_or(idx as i64 + 1))
        } else {
            match frame.list_depth % 2 {
                0 => "•",
                _ => "–",
            }
            .to_string()
        };
        let mut p = sink.para();
        spacing(&mut p, 0.0, if tight { 1.5 } else { 3.0 });
        p.set_indent_left(Length::mm(frame.indent + gutter));
        p.set_hanging_indent(Length::mm(gutter));
        p.set_add_tab_stop(TabAlignment::Left, Length::mm(frame.indent + gutter));
        let body = RunStyle::body();
        let marker_style = if ordered { body.clone().bold().color(&ctx.accent) } else { body.clone().color(&ctx.accent) };
        styled_run(&mut p, &marker, &marker_style);
        tab(&mut p, &body);
        write_inlines(ctx, &mut p, &item.content, &body, frame.indented(gutter).inner_width());
        if let Some(children) = &item.children {
            render_blocks(sink, ctx, &frame.nested_list(gutter), children);
        }
    }
}

// ---------------------------------------------------------------------------
// Tables
// ---------------------------------------------------------------------------

fn column_widths(total: f64, cols: usize, weights: Option<&[f64]>) -> Vec<f64> {
    let weights: Vec<f64> = match weights {
        Some(w) if w.len() == cols && w.iter().all(|x| *x > 0.0) => w.to_vec(),
        _ => vec![1.0; cols],
    };
    let sum: f64 = weights.iter().sum();
    weights.iter().map(|w| total * w / sum).collect()
}

/// Content-driven column weights: the longest single word (which cannot
/// wrap) sets a floor, the average line length adds a share, so label
/// columns get room and numeric columns stay compact.
fn auto_column_weights(rows: &[Vec<TableCell>], cols: usize) -> Option<Vec<f64>> {
    if cols < 2 {
        return None;
    }
    let mut longest_word = vec![0usize; cols];
    let mut total_chars = vec![0usize; cols];
    for row in rows {
        let mut col = 0usize;
        for cell in row {
            let span = cell.col_span.unwrap_or(1).max(1) as usize;
            if span == 1 && col < cols {
                let text = cell_plain_text(&cell.blocks);
                let word = text.split_whitespace().map(|w| w.chars().count()).max().unwrap_or(0);
                longest_word[col] = longest_word[col].max(word);
                total_chars[col] = total_chars[col].max(text.chars().count());
            }
            col += span;
        }
    }
    let weights: Vec<f64> = (0..cols)
        .map(|c| {
            let floor = (longest_word[c] as f64).clamp(3.0, 22.0);
            let body = (total_chars[c] as f64).sqrt().clamp(2.0, 9.0);
            floor + body
        })
        .collect();
    Some(weights)
}

fn inline_plain_text(inlines: &[Inline]) -> String {
    inlines.iter().map(|i| match i {
        Inline::Html { fallback, .. } => inline_plain_text(fallback),
        Inline::Text { text, .. } | Inline::Link { text, .. } => text.clone(),
        Inline::Math { tex, .. } => tex.clone(),
        Inline::Break => "\n".to_string(),
        Inline::Blank { width, answer, reveal } => if reveal.unwrap_or(false) { answer.clone().unwrap_or_default() } else { "_".repeat((*width).min(120) as usize) },
        Inline::Check { shape, checked } => check_glyph(shape.unwrap_or_default(), checked.unwrap_or(false)).to_string(),
    }).collect::<Vec<_>>().join("")
}

fn cell_plain_text(blocks: &[Block]) -> String {
    let mut out = String::new();
    for block in blocks {
        match block {
            Block::Paragraph { content, .. } | Block::Heading { content, .. } => {
                for inline in content {
                    match inline {
                        Inline::Html { fallback, .. } => out.push_str(&inline_plain_text(fallback)),
                        Inline::Text { text, .. } | Inline::Link { text, .. } => out.push_str(text),
                        Inline::Math { tex, .. } => out.push_str(tex),
                        Inline::Blank { .. } => out.push_str("________"),
                        Inline::Check { shape, checked } => out.push_str(check_glyph(shape.unwrap_or_default(), checked.unwrap_or(false))),
                        Inline::Break => out.push(' '),
                    }
                }
                out.push(' ');
            }
            Block::List { items, .. } => {
                for item in items {
                    out.push_str(&cell_plain_text(&[Block::Paragraph {
                        content: item.content.clone(),
                        style: None,
                        align: None,
                        trailing: None,
                        indent: None,
                        keep_with_next: None,
                    }]));
                }
            }
            _ => out.push_str("          "),
        }
    }
    out
}

type RowMerges = Vec<Vec<Option<VMerge>>>;

/// Rows with every cell a `rowSpan` covers written out as an empty one, as Word stores merged
/// cells, and each cell's place in its merge. Spans reaching past the table or into a cell the
/// row below already fills end there.
fn fill_row_spans(rows: &[Vec<TableCell>]) -> (Vec<Vec<TableCell>>, RowMerges) {
    let span_of = |cell: &TableCell| cell.col_span.unwrap_or(1).max(1) as usize;
    /// A cell above that still reaches into the current row.
    struct Open { col: usize, span: usize, rows_left: usize, cell: TableCell }
    let mut open: Vec<Open> = Vec::new();
    let mut filled = Vec::with_capacity(rows.len());
    let mut merges = Vec::with_capacity(rows.len());
    for (ri, row) in rows.iter().enumerate() {
        let mut cells = Vec::new();
        let mut states = Vec::new();
        let mut next_open = Vec::new();
        let mut col = 0usize;
        let mut own = row.iter().peekable();
        open.sort_by_key(|o: &Open| o.col);
        let mut above = std::mem::take(&mut open).into_iter().peekable();
        loop {
            if above.peek().is_some_and(|o| o.col < col) {
                above.next();
                continue;
            }
            // A short row still reaches the merged cells further right.
            if above.peek().is_some_and(|o| o.col == col || own.peek().is_none()) {
                let mut o = above.next().expect("peeked");
                if o.col > col {
                    cells.push(TableCell { col_span: Some((o.col - col) as u32), ..TableCell::default() });
                    states.push(None);
                }
                col = o.col + o.span;
                cells.push(o.cell.clone());
                states.push(Some(VMerge::Continue));
                o.rows_left -= 1;
                if o.rows_left > 0 {
                    next_open.push(o);
                }
                continue;
            }
            let Some(cell) = own.next() else { break };
            let span = span_of(cell);
            let rows_left = (cell.row_span.unwrap_or(1).max(1) as usize - 1).min(rows.len() - 1 - ri);
            if rows_left > 0 {
                let empty = TableCell { col_span: cell.col_span, shade: cell.shade, ..TableCell::default() };
                next_open.push(Open { col, span, rows_left, cell: empty });
            }
            states.push((rows_left > 0).then_some(VMerge::Restart));
            cells.push(cell.clone());
            col += span;
        }
        filled.push(cells);
        merges.push(states);
        open = next_open;
    }
    (filled, merges)
}

/// A merged cell of a few rows prints on one page; a longer one may break between its rows.
fn keep_spanned_rows(table: &mut Table<'_>, merges: &RowMerges, cols: usize) {
    const SHORT_SPAN: usize = 5;
    let continues = |ri: usize| merges.get(ri).is_some_and(|row| row.contains(&Some(VMerge::Continue)));
    let mut ri = 0;
    while ri < merges.len() {
        let mut end = ri;
        while continues(end + 1) {
            end += 1;
        }
        if end > ri && end - ri < SHORT_SPAN {
            for r in ri..end {
                keep_table_row(table, r, cols);
            }
        }
        ri = end + 1;
    }
}

#[allow(clippy::too_many_arguments)]
fn render_table<S: Sink>(
    sink: &mut S,
    ctx: &mut Ctx,
    frame: &Frame,
    rows: &[Vec<TableCell>],
    columns: Option<&[f64]>,
    header_rows: usize,
    style: TableStyle,
    dense: bool,
) {
    let spanned = rows.iter().flatten().any(|c| c.row_span.unwrap_or(1) > 1).then(|| fill_row_spans(rows));
    let (rows, merges) = match &spanned {
        Some((rows, merges)) => (rows.as_slice(), Some(merges)),
        None => (rows, None),
    };
    let cols = rows.iter().map(|r| r.iter().map(|c| c.col_span.unwrap_or(1).max(1) as usize).sum::<usize>()).max().unwrap_or(0);
    if cols == 0 || rows.is_empty() {
        return;
    }
    let total = frame.inner_width();
    let auto = auto_column_weights(rows, cols);
    let widths = column_widths(total, cols, columns.or(auto.as_deref()));
    let (pad_v, pad_h) = if dense { (0.8, 1.8) } else { (1.4, 2.2) };

    let mut table = sink.table(rows.len(), cols);
    table.set_width(Length::mm(total));
    table.set_layout_fixed();
    if frame.indent > 0.0 {
        table.set_indent(Length::mm(frame.indent));
    }
    for (i, w) in widths.iter().enumerate() {
        table.set_column_width(i, Length::mm(*w));
    }
    match style {
        TableStyle::Grid | TableStyle::Rules => table.set_borders(BorderStyle::Single, 4, t::RULE),
        TableStyle::Plain => table.set_borders(BorderStyle::None, 0, "auto"),
    }
    table.set_cell_margins(Length::mm(pad_v), Length::mm(pad_h), Length::mm(pad_v), Length::mm(pad_h));

    for (ri, row_cells) in rows.iter().enumerate() {
        let is_header = ri < header_rows;
        if let Some(mut row) = table.row(ri) {
            if is_header {
                row.set_header();
            }
            row.set_cant_split();
        }
        let mut col = 0usize;
        for (cell_index, cell_ir) in row_cells.iter().enumerate() {
            let span = cell_ir.col_span.unwrap_or(1).max(1) as usize;
            // A grid span consumes physical cells. Later cells are indexed by
            // their position in the row, while widths use logical grid columns.
            if span > 1 {
                table.set_cell_grid_span_checked(ri, cell_index, Some(span as u32))
                    .expect("fresh table has enough empty cells for the computed spans");
            }
            let Some(mut cell) = table.cell(ri, cell_index) else { break };
            let cell_w: f64 = widths[col..col + span].iter().sum();
            cell.set_width(Length::mm(cell_w));
            if is_header || cell_ir.shade.unwrap_or(false) {
                cell.set_shading(t::SOFT);
            }
            cell.set_vertical_alignment(match cell_ir.v_align.unwrap_or_default() {
                VAlign::Top => VerticalAlignment::Top,
                VAlign::Middle => VerticalAlignment::Center,
                VAlign::Bottom => VerticalAlignment::Bottom,
            });
            let inner = Frame::new(cell_w - 2.0 * pad_h);
            render_cell_blocks(&mut cell, ctx, &inner, &cell_ir.blocks, is_header, cell_ir.align);
            col += span;
        }
    }
    if let Some(merges) = merges {
        for (ri, row) in merges.iter().enumerate() {
            for (ci, merge) in row.iter().enumerate().filter(|(_, merge)| merge.is_some()) {
                table.set_cell_vertical_merge(ri, ci, *merge)
                    .expect("merged cells continue a cell of the same width in the row above");
            }
        }
        keep_spanned_rows(&mut table, merges, cols);
    }
    // Header rows never print alone at the foot of a page; they repeat on the next one anyway.
    if header_rows < rows.len() {
        for ri in 0..header_rows {
            keep_table_row(&mut table, ri, cols);
        }
    }
    keep_table_rows(&mut table, rows.len(), cols, ctx.keep);
    gap(sink, 4.0);
}

/// Cell content with table-specific tweaks: compact paragraph spacing, bold
/// header text, optional horizontal alignment.
fn render_cell_blocks(cell: &mut Cell<'_>, ctx: &mut Ctx, frame: &Frame, blocks: &[Block], header: bool, align: Option<Align>) {
    let before = cell.paragraph_count();
    for block in blocks {
        match block {
            Block::Paragraph { content, style, align: p_align, trailing, indent, keep_with_next: _ } => {
                let style = style.unwrap_or_default();
                let mut p = cell.para();
                spacing(&mut p, 0.0, 1.5);
                let extra = indent.unwrap_or(0) as f64 * t::LIST_INDENT_MM;
                let line_mm = frame.indented(extra).inner_width();
                if extra > 0.0 {
                    p.set_indent_left(Length::mm(extra));
                }
                set_align(&mut p, p_align.or(align));
                let mut rs = run_style_for(style);
                if header {
                    rs.bold = true;
                }
                if style == ParagraphStyle::Body {
                    rs.size = t::PT_BODY - 0.5;
                }
                if style == ParagraphStyle::Label {
                    let upper: Vec<Inline> = content.iter().map(uppercase_inline).collect();
                    write_inlines(ctx, &mut p, &upper, &rs, line_mm);
                } else {
                    write_inlines(ctx, &mut p, content, &rs, line_mm);
                }
                if let Some(tr) = trailing.as_ref().filter(|tr| !tr.is_empty()) {
                    p.set_add_tab_stop(TabAlignment::Right, Length::mm(frame.width));
                    tab(&mut p, &rs);
                    write_inlines(ctx, &mut p, tr, &rs, line_mm);
                }
            }
            other => render_block(cell, ctx, frame, other),
        }
    }
    if cell.paragraph_count() > before {
        cell.remove_first_empty_paragraph();
    }
}

// ---------------------------------------------------------------------------
// Panels
// ---------------------------------------------------------------------------

fn render_panel<S: Sink>(sink: &mut S, ctx: &mut Ctx, frame: &Frame, variant: PanelVariant, label: Option<&str>, blocks: &[Block]) {
    let colors = panel_colors(variant);
    let total = frame.inner_width();
    let pad_h = 3.5;
    let pad_v = 2.4;
    let body_w = total;

    // One table row per content unit (paragraph, list item, …) so both Word
    // and the PDF layout engine can break a long panel between units instead
    // of pushing the whole card to the next page.
    let units = panel_units(blocks);
    if units.is_empty() {
        return;
    }
    let label = label.filter(|l| !l.trim().is_empty());
    let row_count = units.len();

    gap(sink, 2.0);
    let mut table = sink.table(row_count, 1);
    table.set_width(Length::mm(total));
    table.set_layout_fixed();
    if frame.indent > 0.0 {
        table.set_indent(Length::mm(frame.indent));
    }
    table.set_column_width(0, Length::mm(body_w));
    table.set_borders(BorderStyle::None, 0, "auto");
    table.set_cell_margins(Length::mm(0.0), Length::mm(pad_h), Length::mm(0.0), Length::mm(pad_h));

    let inner = Frame::new(body_w - 2.0 * pad_h);
    let last = row_count - 1;
    for (row_idx, unit) in units.iter().enumerate() {
        if let Some(mut row) = table.row(row_idx) {
            if estimate_chars(unit) <= 320 {
                row.set_cant_split();
            }
        }
        if let Some(mut cell) = table.cell(row_idx, 0) {
            cell.set_width(Length::mm(body_w));
            cell.set_shading(colors.fill);
            // The label shares the first row with the first unit so it can
            // never be orphaned at the bottom of a page.
            if row_idx == 0 {
                if let Some(label) = label {
                    let mut p = cell.paragraph_mut(0).expect("fresh cell has a paragraph");
                    spacing(&mut p, pad_v, 1.5);
                    p.set_keep_with_next(true);
                    let style = RunStyle::body().with_size(t::PT_LABEL).bold().color(colors.bar);
                    styled_runs(&mut p, &label.to_uppercase(), &style, |run, _| { run.set_character_spacing(Length::pt(0.7)); });
                }
            }
            render_blocks(&mut cell, ctx, &inner, unit);
            cell.remove_first_empty_paragraph();
            if row_idx == 0 && label.is_none() {
                if let Some(mut p) = cell.paragraph_mut(0) {
                    p.set_space_before(Length::pt(pad_v * 72.0 / 25.4));
                }
            }
            if row_idx == last {
                let n = cell.paragraph_count();
                if let Some(mut p) = cell.paragraph_mut(n.saturating_sub(1)) {
                    p.set_space_after(Length::pt(pad_v * 72.0 / 25.4));
                }
            }
        }
    }
    gap(sink, 5.0);
}

/// Split panel content into breakable units: every block is a unit, except
/// lists which contribute one unit per top-level item (numbering preserved).
fn panel_units(blocks: &[Block]) -> Vec<Vec<Block>> {
    let mut units: Vec<Vec<Block>> = Vec::new();
    for block in blocks {
        match block {
            Block::List { ordered, items, tight } => {
                for (idx, item) in items.iter().enumerate() {
                    let mut single = item.clone();
                    single.number = Some(item.number.unwrap_or(idx as i64 + 1));
                    units.push(vec![Block::List { ordered: *ordered, items: vec![single], tight: *tight }]);
                }
            }
            other => units.push(vec![other.clone()]),
        }
    }
    units
}

/// Rough content size (characters, images count as a paragraph's worth) used
/// for keep-together heuristics.
fn estimate_chars(blocks: &[Block]) -> usize {
    fn inl(inlines: &[Inline]) -> usize {
        inlines
            .iter()
            .map(|i| match i {
                Inline::Html { fallback, .. } => inl(fallback),
                Inline::Text { text, .. } => text.chars().count(),
                Inline::Math { tex, .. } => tex.chars().count(),
                Inline::Link { text, .. } => text.chars().count(),
                Inline::Blank { .. } => 12,
                Inline::Check { .. } => 2,
                Inline::Break => 40,
            })
            .sum()
    }
    fn items(list: &[ListItem]) -> usize {
        list.iter().map(|it| 20 + inl(&it.content) + it.children.as_deref().map(estimate_chars).unwrap_or(0)).sum()
    }
    blocks
        .iter()
        .map(|b| match b {
            Block::Paragraph { content, .. } => 20 + inl(content),
            Block::Heading { content, .. } => 40 + inl(content),
            Block::List { items: list, .. } => items(list),
            Block::Table { rows, .. } => rows.iter().map(|r| 40 + r.iter().map(|c| estimate_chars(&c.blocks)).sum::<usize>()).sum(),
            Block::Panel { blocks, .. } => 40 + estimate_chars(blocks),
            Block::Html { fallback, .. } => estimate_chars(fallback),
            Block::Image { .. } | Block::Gallery { .. } => 600,
            Block::Facts { rows } => rows.len() * 60,
            Block::AnswerLines { lines } => *lines as usize * 90,
            Block::AnswerBox { height_mm } => (*height_mm * 18.0).round().max(200.0) as usize,
            Block::Fields { .. } => 80,
            Block::Task { blocks, .. } => 30 + estimate_chars(blocks),
            Block::Options { items: opts, .. } => opts.iter().map(|o| 10 + inl(&o.content)).sum(),
            Block::Cards { columns, height_mm, items: cards, .. } => {
                let cols = (*columns).max(1) as usize;
                let row_min = height_mm.map(|h| (h * 18.0).round().max(0.0) as usize).unwrap_or(60);
                cards.chunks(cols).map(|row| {
                    row.iter()
                        .map(|c| 60 + c.parts.iter().map(|p| estimate_chars(&p.blocks)).sum::<usize>())
                        .max()
                        .unwrap_or(0)
                        .max(row_min)
                }).sum()
            }
            Block::Grid { rows, .. } => rows.iter().map(|r| 10 + r.len() * 8).sum(),
            Block::Spacer { height_mm } => (*height_mm * 18.0).round().max(0.0) as usize,
            Block::Rule { .. } | Block::PageBreak => 10,
        })
        .sum()
}

/// Last paragraph in a shaded cell should not carry its bottom spacing.
#[allow(dead_code)]
fn trim_trailing_space(cell: &mut Cell<'_>) {
    let n = cell.paragraph_count();
    if n == 0 {
        return;
    }
    if let Some(mut p) = cell.paragraph_mut(n - 1) {
        p.set_space_after(Length::pt(0.0));
    }
}

// ---------------------------------------------------------------------------
// Facts (key / value card)
// ---------------------------------------------------------------------------

fn render_facts<S: Sink>(sink: &mut S, ctx: &mut Ctx, frame: &Frame, rows: &[crate::ir::FactRow]) {
    if rows.is_empty() {
        return;
    }
    let total = frame.inner_width();
    let label_w = 34.0;
    let value_w = total - label_w;
    let pad_h = 2.4;
    let pad_v = 1.8;

    let mut table = sink.table(rows.len(), 2);
    table.set_width(Length::mm(total));
    table.set_layout_fixed();
    if frame.indent > 0.0 {
        table.set_indent(Length::mm(frame.indent));
    }
    table.set_column_width(0, Length::mm(label_w));
    table.set_column_width(1, Length::mm(value_w));
    table.set_borders(BorderStyle::Single, 4, t::RULE);
    table.set_cell_margins(Length::mm(pad_v), Length::mm(pad_h), Length::mm(pad_v), Length::mm(pad_h));

    for (ri, row) in rows.iter().enumerate() {
        if let Some(mut r) = table.row(ri) {
            r.set_cant_split();
        }
        if let Some(mut cell) = table.cell(ri, 0) {
            cell.set_width(Length::mm(label_w));
            cell.set_shading(t::SOFT);
            let mut p = cell.paragraph_mut(0).expect("fresh cell has a paragraph");
            spacing(&mut p, 1.0, 0.0);
            let style = RunStyle::body().with_size(t::PT_LABEL).bold().color(t::MUTED);
            styled_runs(&mut p, &row.label.to_uppercase(), &style, |run, _| { run.set_character_spacing(Length::pt(0.5)); });
        }
        if let Some(mut cell) = table.cell(ri, 1) {
            cell.set_width(Length::mm(value_w));
            let inner = Frame::new(value_w - 2.0 * pad_h);
            render_cell_blocks(&mut cell, ctx, &inner, &row.blocks, false, None);
            trim_trailing_space(&mut cell);
        }
    }
    gap(sink, 6.0);
}

// ---------------------------------------------------------------------------
// Images
// ---------------------------------------------------------------------------

/// Fit an image into the frame: never wider than `max_width` of the frame,
/// never taller than `max_height_mm`, never upscaled past ~110 dpi.
fn fit_image(img: &EmbeddedImage, frame_w: f64, max_width: f64, max_height_mm: f64) -> (f64, f64) {
    let aspect = img.height_px.max(1) as f64 / img.width_px.max(1) as f64;
    let natural_w = img.width_px as f64 * 25.4 / 110.0;
    let mut w = (frame_w * max_width).min(natural_w.max(45.0)).min(frame_w);
    let mut h = w * aspect;
    if h > max_height_mm {
        h = max_height_mm;
        w = h / aspect;
    }
    (w, h)
}

fn render_image<S: Sink>(sink: &mut S, ctx: &mut Ctx, frame: &Frame, image: &Image, align: Option<Align>, container_height: Option<f64>) {
    let key = image_key(image);
    let Some(img) = ctx.images.get(&key) else {
        return;
    };
    let max_height = match (image.max_height_mm, container_height) {
        (Some(requested), Some(limit)) => requested.min(limit),
        (Some(height), None) | (None, Some(height)) => height,
        (None, None) => 72.0,
    };
    let (w, h) = fit_image(img, frame.inner_width(), image.max_width.unwrap_or(1.0), max_height);
    let has_caption = image.caption.as_deref().map(|c| !c.trim().is_empty()).unwrap_or(false);
    {
        let mut p = sink.picture(img, Length::mm(w), Length::mm(h));
        p.set_alignment(match align {
            Some(Align::Left) => Alignment::Left,
            Some(Align::Right) => Alignment::Right,
            _ => Alignment::Center,
        });
        p.set_space_before(Length::pt(4.0));
        p.set_space_after(Length::pt(if has_caption { 1.0 } else { 6.0 }));
        p.set_keep_together(true);
        if has_caption {
            p.set_keep_with_next(true);
        }
        if frame.indent > 0.0 {
            p.set_indent_left(Length::mm(frame.indent));
        }
    }
    if let Some(caption) = image.caption.as_deref().filter(|c| !c.trim().is_empty()) {
        let mut p = sink.para();
        apply_paragraph_style(&mut p, frame, ParagraphStyle::Caption);
        write_inlines(
            ctx,
            &mut p,
            &[Inline::Text { text: caption.trim().to_string(), bold: None, italic: None, underline: None, strike: None, code: None, sup: None, sub: None, tone: None, color: None, highlight: None }],
            &run_style_for(ParagraphStyle::Caption),
            frame.inner_width(),
        );
    }
}

fn render_gallery<S: Sink>(sink: &mut S, ctx: &mut Ctx, frame: &Frame, images: &[Image]) {
    let present: Vec<&Image> = images.iter().filter(|i| ctx.images.contains_key(&image_key(i))).collect();
    if present.is_empty() {
        return;
    }
    if present.len() == 1 {
        render_image(sink, ctx, frame, present[0], Some(Align::Center), Some(85.0));
        return;
    }
    let per_row = present.len().min(3);
    let total = frame.inner_width();
    let pad_h = 1.5;
    let col_w = total / per_row as f64;
    for chunk in present.chunks(per_row) {
        let mut table = sink.table(1, per_row);
        table.set_width(Length::mm(total));
        table.set_layout_fixed();
        if frame.indent > 0.0 {
            table.set_indent(Length::mm(frame.indent));
        }
        for i in 0..per_row {
            table.set_column_width(i, Length::mm(col_w));
        }
        table.set_borders(BorderStyle::None, 0, "auto");
        table.set_cell_margins(Length::mm(0.5), Length::mm(pad_h), Length::mm(0.5), Length::mm(pad_h));
        if let Some(mut row) = table.row(0) {
            row.set_cant_split();
        }
        for (i, image) in chunk.iter().enumerate() {
            let Some(mut cell) = table.cell(0, i) else { continue };
            cell.set_width(Length::mm(col_w));
            let inner = Frame::new(col_w - 2.0 * pad_h);
            let max_h = if per_row == 2 { 70.0 } else { 55.0 };
            render_image(&mut cell, ctx, &inner, image, Some(Align::Center), Some(max_h));
            cell.remove_first_empty_paragraph();
        }
    }
    gap(sink, 3.0);
}

// ---------------------------------------------------------------------------
// Worksheet primitives
// ---------------------------------------------------------------------------

fn render_fields<S: Sink>(sink: &mut S, frame: &Frame, items: &[Field]) {
    if items.is_empty() {
        return;
    }
    let total = frame.inner_width();
    let label_style = RunStyle::body().with_size(t::PT_SMALL).color(t::MUTED);
    // Estimated natural widths → scale to fill the line.
    let natural: Vec<f64> = items
        .iter()
        .map(|f| f.label.chars().count() as f64 * t::char_width_mm(t::PT_SMALL) + 3.0 + f.width_mm + f.value.as_deref().map(|v| v.chars().count() as f64 * t::char_width_mm(t::PT_BODY)).unwrap_or(0.0) + 4.0)
        .collect();
    let sum: f64 = natural.iter().sum();
    let scale = if sum > total { total / sum } else { 1.0 };
    let widths: Vec<f64> = natural.iter().map(|w| w * scale).collect();
    let used: f64 = widths.iter().sum();

    let cols = items.len();
    let mut table = sink.table(1, cols);
    table.set_width(Length::mm(used.min(total)));
    table.set_layout_fixed();
    if frame.indent > 0.0 {
        table.set_indent(Length::mm(frame.indent));
    }
    for (i, w) in widths.iter().enumerate() {
        table.set_column_width(i, Length::mm(*w));
    }
    table.set_borders(BorderStyle::None, 0, "auto");
    table.set_cell_margins(Length::mm(1.0), Length::mm(0.0), Length::mm(1.0), Length::mm(0.0));
    for (i, field) in items.iter().enumerate() {
        let Some(mut cell) = table.cell(0, i) else { continue };
        cell.set_width(Length::mm(widths[i]));
        cell.set_vertical_alignment(VerticalAlignment::Bottom);
        let mut p = cell.paragraph_mut(0).expect("fresh cell has a paragraph");
        spacing(&mut p, 4.0, 0.0);
        styled_run(&mut p, &format!("{}: ", field.label), &label_style);
        let blank_w = field.width_mm * scale;
        let underscores = (blank_w / (t::char_width_mm(t::PT_BODY) * 1.0)).round().max(4.0) as usize;
        styled_run(&mut p, &"_".repeat(underscores), &RunStyle::body().color(t::BLANK_LINE));
        if let Some(v) = field.value.as_deref() {
            styled_run(&mut p, v, &RunStyle::body().bold());
        }
    }
    gap(sink, 4.0);
}

// Older callers put the whole question, including code, into prompt inlines.
// Recognize code-only lines while keeping inline identifiers inside prose.
fn split_legacy_code_prompt(prompt: &[Inline]) -> Option<Vec<Block>> {
    let lines: Vec<&[Inline]> = prompt.split(|inline| matches!(inline, Inline::Break)).collect();
    let is_code = |line: &&[Inline]| !line.is_empty() && line.iter().any(|i| matches!(i, Inline::Text { code: Some(true), .. })) &&
        line.iter().all(|i| matches!(i, Inline::Text { code: Some(true), .. }) || matches!(i, Inline::Text { text, .. } if text.trim().is_empty()));
    if !lines.iter().any(is_code) { return None; }
    let mut result: Vec<Block> = Vec::new();
    for line in lines {
        let code = is_code(&line);
        let style = if code { ParagraphStyle::Code } else { ParagraphStyle::Body };
        if let Some(Block::Paragraph { content, style: Some(previous), .. }) = result.last_mut() {
            if *previous == style {
                content.push(Inline::Break);
                content.extend_from_slice(line);
                continue;
            }
        }
        result.push(Block::Paragraph { content: line.to_vec(), style: Some(style), align: None, trailing: None, indent: None, keep_with_next: None });
    }
    Some(result)
}

fn render_task<S: Sink>(sink: &mut S, ctx: &mut Ctx, frame: &Frame, number: Option<i64>, points: Option<&str>, prompt: &[Inline], blocks: &[Block]) {
    if let Some(mut rich) = split_legacy_code_prompt(prompt) {
        let lead = if matches!(rich.first(), Some(Block::Paragraph { style: Some(ParagraphStyle::Body), .. })) {
            match rich.remove(0) { Block::Paragraph { content, .. } => content, _ => unreachable!() }
        } else { Vec::new() };
        rich.extend_from_slice(blocks);
        render_task(sink, ctx, frame, number, points, &lead, &rich);
        return;
    }
    let gutter = t::TASK_GUTTER_MM;
    let inner = frame.indented(gutter);
    let mut body_blocks: &[Block] = blocks;

    // Prompt line (or, when there is no prompt, the first paragraph of the body).
    let mut p = sink.para();
    p.set_space_before(Length::pt(9.0));
    p.set_space_after(Length::pt(3.0));
    p.set_line_spacing_at_least(t::line_pitch_pt(t::PT_BODY, t::LINE_MULTIPLE));
    p.set_indent_left(Length::mm(frame.indent + gutter));
    p.set_hanging_indent(Length::mm(gutter));
    p.set_add_tab_stop(TabAlignment::Left, Length::mm(frame.indent + gutter));
    p.set_keep_with_next(true);
    p.set_keep_together(true);
    let num_style = RunStyle::body().with_size(t::PT_BODY + 0.5).bold().color(&ctx.accent);
    if let Some(n) = number {
        styled_run(&mut p, &format!("{n}."), &num_style);
    }
    tab(&mut p, &RunStyle::body());
    let prompt_style = RunStyle::body().bold();
    let mut trailing: Option<&[Inline]> = None;
    if !prompt.is_empty() {
        write_inlines(ctx, &mut p, prompt, &prompt_style, inner.inner_width());
    } else if let Some((Block::Paragraph { content, trailing: tr, style: None | Some(ParagraphStyle::Body | ParagraphStyle::Lead | ParagraphStyle::Small | ParagraphStyle::Caption | ParagraphStyle::Label), .. }, rest)) = blocks.split_first() {
        write_inlines(ctx, &mut p, content, &RunStyle::body(), inner.inner_width());
        trailing = tr.as_deref().filter(|x| !x.is_empty());
        body_blocks = rest;
    }
    if points.is_some() || trailing.is_some() {
        p.set_add_tab_stop(TabAlignment::Right, Length::mm(frame.width));
        tab(&mut p, &RunStyle::body());
        if let Some(tr) = trailing {
            write_inlines(ctx, &mut p, tr, &RunStyle::body(), inner.inner_width());
            if points.is_some() {
                styled_run(&mut p, "    ", &RunStyle::body());
            }
        }
        if let Some(pts) = points {
            styled_run(&mut p, pts, &RunStyle::body().with_size(t::PT_META).color(t::MUTED));
        }
    }
    drop(p);

    // Short tasks never straddle a page: chain their paragraphs (and table
    // rows) with keep-with-next, leaving the very last one free so the chain
    // does not swallow the following task.
    let chain = estimate_chars(body_blocks) <= t::KEEP_TASK_CHARS;
    let last_index = body_blocks.len().saturating_sub(1);
    for (index, block) in body_blocks.iter().enumerate() {
        ctx.keep = match (chain, index == last_index) {
            (false, _) => Keep::Off,
            (true, false) => Keep::All,
            (true, true) => Keep::ExceptLast,
        };
        let start = sink.direct_paragraph_count();
        render_block(sink, ctx, &inner, block);
        let end = sink.direct_paragraph_count();
        let limit = match ctx.keep {
            Keep::Off => start,
            Keep::All => end,
            Keep::ExceptLast => end.saturating_sub(1),
        };
        for i in start..limit {
            if let Some(mut para) = sink.direct_paragraph(i) {
                para.set_keep_with_next(true);
            }
        }
    }
    ctx.keep = Keep::Off;
}

fn render_options<S: Sink>(sink: &mut S, ctx: &mut Ctx, frame: &Frame, columns: Option<u8>, items: &[OptionItem], reveal: bool, marker: OptionMarker) {
    let gutter = if marker == OptionMarker::Letter { t::OPTION_GUTTER_MM } else { t::CHECK_GUTTER_MM };
    let cols = columns.unwrap_or(1).clamp(1, 4) as usize;
    let has_images = items.iter().any(|i| i.image.is_some());
    if cols == 1 || has_images {
        for item in items {
            write_option(sink, ctx, frame, gutter, item, reveal, marker);
        }
        gap(sink, 2.0);
        return;
    }
    let total = frame.inner_width();
    let col_w = total / cols as f64;
    let rows = items.len().div_ceil(cols);
    let mut table = sink.table(rows, cols);
    table.set_width(Length::mm(total));
    table.set_layout_fixed();
    if frame.indent > 0.0 {
        table.set_indent(Length::mm(frame.indent));
    }
    for c in 0..cols {
        table.set_column_width(c, Length::mm(col_w));
    }
    table.set_borders(BorderStyle::None, 0, "auto");
    table.set_cell_margins(Length::mm(0.0), Length::mm(0.0), Length::mm(0.0), Length::mm(0.0));
    for (i, item) in items.iter().enumerate() {
        let (r, c) = (i / cols, i % cols);
        let Some(mut cell) = table.cell(r, c) else { continue };
        cell.set_width(Length::mm(col_w));
        // Wrapped text keeps clear of the next column's letter or tick target.
        let gap = if c + 1 < cols { t::OPTION_COLUMN_GAP_MM } else { 0.0 };
        if gap > 0.0 {
            cell.set_margins_checked(Length::mm(0.0), Length::mm(gap), Length::mm(0.0), Length::mm(0.0))
                .expect("option column gap is a small nonnegative length");
        }
        let inner = Frame::new(col_w - gap);
        write_option(&mut cell, ctx, &inner, gutter, item, reveal, marker);
        cell.remove_first_empty_paragraph();
    }
    keep_table_rows(&mut table, rows, cols, ctx.keep);
    gap(sink, 3.0);
}

fn write_option<S: Sink>(sink: &mut S, ctx: &mut Ctx, frame: &Frame, gutter: f64, item: &OptionItem, reveal: bool, marker: OptionMarker) {
    let correct = reveal && item.correct.unwrap_or(false);
    let mut p = sink.para();
    spacing(&mut p, 0.0, 2.0);
    p.set_indent_left(Length::mm(frame.indent + gutter));
    p.set_hanging_indent(Length::mm(gutter));
    p.set_add_tab_stop(TabAlignment::Left, Length::mm(frame.indent + gutter));
    match marker {
        OptionMarker::Letter => {
            let label_style = if correct {
                RunStyle::body().bold().color(t::ANSWER)
            } else {
                RunStyle::body().bold().color(&ctx.accent)
            };
            styled_run(&mut p, &format!("{})", item.label), &label_style);
        }
        OptionMarker::Circle => write_check(&mut p, CheckShape::Circle, correct, &RunStyle::body()),
        OptionMarker::Square => write_check(&mut p, CheckShape::Square, correct, &RunStyle::body()),
    }
    tab(&mut p, &RunStyle::body());
    let text_style = if correct { RunStyle::body().bold().color(t::ANSWER) } else { RunStyle::body() };
    write_inlines(ctx, &mut p, &item.content, &text_style, frame.indented(gutter).inner_width());
    if let Some(image) = &item.image {
        let f = frame.indented(gutter);
        render_image(sink, ctx, &f, image, Some(Align::Left), Some(45.0));
    }
}

// ---------------------------------------------------------------------------
// Header / footer (raw WordprocessingML so we get PAGE / NUMPAGES fields)
// ---------------------------------------------------------------------------

fn xml_escape(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

fn rpr(size_half_pt: u32, color: &str, bold: bool) -> String {
    format!(
        "<w:rPr><w:rFonts w:ascii=\"{f}\" w:hAnsi=\"{f}\" w:cs=\"{f}\"/>{b}<w:color w:val=\"{color}\"/><w:sz w:val=\"{s}\"/><w:szCs w:val=\"{s}\"/></w:rPr>",
        f = t::FONT_BODY,
        b = if bold { "<w:b/>" } else { "" },
        s = size_half_pt
    )
}

fn text_run(text: &str, rpr_xml: &str) -> String {
    text_font_segments(text).into_iter().map(|(segment, font)| {
        let properties = if font != t::FONT_BODY { rpr_xml.replace(t::FONT_BODY, font) } else { rpr_xml.to_string() };
        format!("<w:r>{properties}<w:t xml:space=\"preserve\">{}</w:t></w:r>", xml_escape(segment))
    }).collect()
}

fn field_run(instr: &str, placeholder: &str, rpr_xml: &str) -> String {
    format!(
        "<w:r>{r}<w:fldChar w:fldCharType=\"begin\"/></w:r><w:r>{r}<w:instrText xml:space=\"preserve\"> {instr} </w:instrText></w:r><w:r>{r}<w:fldChar w:fldCharType=\"separate\"/></w:r><w:r>{r}<w:t>{placeholder}</w:t></w:r><w:r>{r}<w:fldChar w:fldCharType=\"end\"/></w:r>",
        r = rpr_xml
    )
}

fn page_number_runs(format: &str, rpr_xml: &str) -> String {
    let mut out = String::new();
    let mut rest = format;
    loop {
        let next_page = rest.find("{page}");
        let next_pages = rest.find("{pages}");
        let (idx, token, instr, ph) = match (next_page, next_pages) {
            (Some(a), Some(b)) if a <= b => (a, "{page}", "PAGE", "1"),
            (Some(a), None) => (a, "{page}", "PAGE", "1"),
            (_, Some(b)) => (b, "{pages}", "NUMPAGES", "1"),
            (None, None) => {
                if !rest.is_empty() {
                    out.push_str(&text_run(rest, rpr_xml));
                }
                break;
            }
        };
        if idx > 0 {
            out.push_str(&text_run(&rest[..idx], rpr_xml));
        }
        out.push_str(&field_run(instr, ph, rpr_xml));
        rest = &rest[idx + token.len()..];
    }
    out
}

fn install_header_footer(doc: &mut Document, ctx: &mut Ctx, ir: &PrintDocument, m: [f64; 4]) {
    const NS: &str = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
    let right_tab = (ctx.content_w * 56.6929).round() as i64; // mm → twips
    let muted = rpr(17, t::MUTED, false);

    let mut has_header = false;
    if let Some(header) = &ir.header {
        let left = header.left.as_deref().unwrap_or("");
        let right = header.right.as_deref().unwrap_or("");
        if !left.is_empty() || !right.is_empty() {
            has_header = true;
            let border_xml = if header.rule.unwrap_or(false) {
                format!(
                    "<w:pBdr><w:bottom w:val=\"single\" w:sz=\"4\" w:space=\"4\" w:color=\"{}\"/></w:pBdr>",
                    t::RULE
                )
            } else {
                String::new()
            };
            let xml = format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:hdr {NS}><w:p><w:pPr>{border_xml}<w:tabs><w:tab w:val=\"right\" w:pos=\"{right_tab}\"/></w:tabs><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>{l}<w:r>{muted}<w:tab/></w:r>{r}</w:p></w:hdr>",
                l = text_run(left, &muted),
                r = text_run(right, &muted),
            );
            doc.set_raw_header_with_images(xml.into_bytes(), &[], HdrFtrType::Default);
        }
    }

    let footer = ir.footer.as_ref();
    let left = footer.and_then(|f| f.left.as_deref()).unwrap_or("");
    let page_numbers = footer.and_then(|f| f.page_numbers).unwrap_or(false);
    let format = footer.and_then(|f| f.page_number_format.as_deref()).unwrap_or("{page} / {pages}");
    let rule = footer.and_then(|f| f.rule).unwrap_or(false);
    let mark = ir.watermark.as_ref().and_then(|w| footer_mark(ctx, w));
    let has_footer = !left.is_empty() || page_numbers || mark.is_some();

    let header_dist = if !has_header {
        0.0
    } else if m[0] < 2.0 {
        m[0] * 0.5
    } else {
        t::HEADER_DISTANCE_MM.min((m[0] - 4.0).max(1.5)).min(m[0])
    };
    let footer_dist = if !has_footer {
        0.0
    } else if m[2] < 2.0 {
        m[2] * 0.5
    } else {
        let footer_h = mark.as_ref().map(|mk| mk.height_mm).unwrap_or(3.5).max(3.5);
        (m[2] - footer_h - 0.5).clamp(1.5, t::FOOTER_DISTANCE_MM).min(m[2])
    };
    doc.set_header_footer_distance(Length::mm(header_dist), Length::mm(footer_dist));

    if !has_footer {
        return;
    }
    let left_xml = if left.is_empty() { String::new() } else { text_run(left, &muted) };
    let numbers_xml = if page_numbers { page_number_runs(format, &muted) } else { String::new() };

    // `left ⇥ page numbers` on one right tab; with a mark, the numbers move to
    // a second right tab left of the picture so the two never overlap.
    let (tabs_xml, right_xml, images): (String, String, Vec<(&str, &[u8], &str)>) = match &mark {
        None => (
            format!("<w:tab w:val=\"right\" w:pos=\"{right_tab}\"/>"),
            format!("<w:r>{muted}<w:tab/></w:r>{numbers_xml}"),
            Vec::new(),
        ),
        Some(mark) => {
            let numbers_tab = ((ctx.content_w - mark.width_mm - FOOTER_MARK_GAP_MM) * 56.6929).round() as i64;
            let numbers = if page_numbers { format!("<w:r>{muted}<w:tab/></w:r>{numbers_xml}") } else { String::new() };
            (
                format!("<w:tab w:val=\"right\" w:pos=\"{numbers_tab}\"/><w:tab w:val=\"right\" w:pos=\"{right_tab}\"/>"),
                format!("{numbers}<w:r>{muted}<w:tab/></w:r>{}", mark.drawing_xml(&muted)),
                vec![(FOOTER_MARK_REL_ID, mark.bytes.as_slice(), mark.filename)],
            )
        }
    };
    let xml = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><w:ftr {NS}><w:p><w:pPr>{border_xml}<w:tabs>{tabs_xml}</w:tabs><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>{left_xml}{right_xml}</w:p></w:ftr>",
        border_xml = if rule {
            format!("<w:pBdr><w:top w:val=\"single\" w:sz=\"4\" w:space=\"4\" w:color=\"{}\"/></w:pBdr>", t::RULE)
        } else {
            String::new()
        },
    );
    doc.set_raw_footer_with_images(xml.into_bytes(), &images, HdrFtrType::Default);
}

/// Relationship id the footer picture is authored with; rdocx remaps on clash.
const FOOTER_MARK_REL_ID: &str = "rIdMark";
/// Space between the page number and the footer mark.
const FOOTER_MARK_GAP_MM: f64 = 5.0;
const FOOTER_MARK_DEFAULT_WIDTH_MM: f64 = 22.0;
const EMU_PER_MM: f64 = 36000.0;

struct FooterMark {
    bytes: Vec<u8>,
    filename: &'static str,
    width_mm: f64,
    height_mm: f64,
    alt: String,
}

impl FooterMark {
    /// Inline picture run; sits on the text baseline of the footer line.
    fn drawing_xml(&self, rpr_xml: &str) -> String {
        let cx = (self.width_mm * EMU_PER_MM).round() as i64;
        let cy = (self.height_mm * EMU_PER_MM).round() as i64;
        format!(
            "<w:r>{rpr_xml}<w:drawing><wp:inline xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">\
<wp:extent cx=\"{cx}\" cy=\"{cy}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>\
<wp:docPr id=\"1\" name=\"watermark\" descr=\"{alt}\"/>\
<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" noChangeAspect=\"1\"/></wp:cNvGraphicFramePr>\
<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">\
<pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:nvPicPr><pic:cNvPr id=\"0\" name=\"{file}\"/><pic:cNvPicPr/></pic:nvPicPr>\
<pic:blipFill><a:blip r:embed=\"{rel}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>\
<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr>\
</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>",
            alt = xml_escape(&self.alt),
            file = self.filename,
            rel = FOOTER_MARK_REL_ID,
        )
    }
}

/// Decodes and sizes the footer mark; `None` (with a warning) when the image
/// data is unusable, so a broken logo never blocks the document.
fn footer_mark(ctx: &mut Ctx, mark: &crate::ir::Watermark) -> Option<FooterMark> {
    if let Some((width_px, height_px)) = measure_only(&mark.image) {
        let width_mm = mark.width_mm.unwrap_or(FOOTER_MARK_DEFAULT_WIDTH_MM).clamp(5.0, ctx.content_w / 3.0);
        return Some(FooterMark {
            bytes: STAND_IN_PNG.to_vec(),
            filename: "watermark.png",
            width_mm,
            height_mm: width_mm * height_px as f64 / width_px as f64,
            alt: mark.image.alt.clone().unwrap_or_default(),
        });
    }
    let bytes = match image_bytes(&mark.image) {
        Ok(b) => b,
        Err(e) => {
            ctx.warnings.push(format!("watermark: {e}"));
            return None;
        }
    };
    let Some(info) = oxml_media::probe(&bytes) else {
        ctx.warnings.push(format!("watermark: unsupported or corrupt image ({} bytes, {})", bytes.len(), mark.image.mime));
        return None;
    };
    let filename = match mark.image.mime.as_str() {
        "image/jpeg" => "watermark.jpg",
        "image/gif" => "watermark.gif",
        "image/webp" => "watermark.webp",
        _ => "watermark.png",
    };
    // Never wider than a third of the line: the footer text must keep room.
    let width_mm = mark.width_mm.unwrap_or(FOOTER_MARK_DEFAULT_WIDTH_MM).clamp(5.0, ctx.content_w / 3.0);
    let aspect = info.height_px.max(1) as f64 / info.width_px.max(1) as f64;
    Some(FooterMark {
        bytes,
        filename,
        width_mm,
        height_mm: width_mm * aspect,
        alt: mark.image.alt.clone().unwrap_or_default(),
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn panels_keep_labels_and_soft_fills_without_an_accent_column() {
        let variants = ["tip", "warning", "success", "story", "solution"];
        let blocks: Vec<_> = variants.iter().map(|variant| serde_json::json!({
            "kind": "panel", "variant": variant, "label": variant,
            "blocks": [
                {"kind": "paragraph", "content": [{"kind": "text", "text": "První řádek."}]},
                {"kind": "paragraph", "content": [{"kind": "text", "text": "Druhý řádek."}]}
            ]
        })).collect();
        let ir = parse(&serde_json::json!({
            "version": 1, "locale": "cs", "kind": "worksheet", "title": "Panels", "blocks": blocks
        }).to_string());
        let (mut doc, report) = render(&ir).unwrap();
        assert!(report.warnings.is_empty());
        let bytes = doc.to_bytes().unwrap();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap();
        let mut xml = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("word/document.xml").unwrap(), &mut xml).unwrap();
        // Each content row occupies one column, with no extra empty stripe cell.
        assert_eq!(xml.matches("<w:gridCol ").count(), variants.len());
        assert_eq!(xml.matches("<w:tc>").count(), variants.len() * 2);
        for variant in variants {
            assert!(xml.contains(&variant.to_uppercase()));
        }
        for fill in ["EEF4FD", "FDF5E6", "EBF8F2", "FBF4E8", "EEF7F1"] {
            assert!(xml.contains(&format!("w:fill=\"{fill}\"")));
        }
        assert_eq!(xml.matches("První řádek.").count(), variants.len());
        assert_eq!(xml.matches("Druhý řádek.").count(), variants.len());
        let reopened = Document::from_bytes(&bytes).unwrap();
        assert!(reopened.to_pdf().unwrap().starts_with(b"%PDF"));
    }

    #[test]
    fn code_blocks_keep_literal_text_and_regular_monospace_in_word_and_pdf() {
        let ir = parse(r#"{"version":1,"locale":"cs","kind":"worksheet","title":"Code","blocks":[
          {"kind":"task","number":1,"prompt":[{"kind":"text","text":"Read the code:"}],"blocks":[
            {"kind":"paragraph","style":"code","content":[{"kind":"text","text":"if x < 2:\n\tprint(\"žluťoučký\")\n\nend\n","code":true}]},
            {"kind":"paragraph","content":[{"kind":"text","text":"What happens?"}]}]}]}"#);
        let (mut doc, report) = render(&ir).unwrap();
        assert!(report.warnings.is_empty());
        let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
        let paragraphs = reopened.paragraphs();
        let code = paragraphs.iter().find(|p| p.text().starts_with("if x")).unwrap();
        assert_eq!(code.text(), "if x < 2:\n    print(\"žluťoučký\")\n\nend");
        for run in code.runs() {
            assert_eq!(run.bold_value(), Some(false));
            assert_eq!(run.italic_value(), Some(false));
        }
        assert!(reopened.to_pdf().unwrap().starts_with(b"%PDF"));
    }

    #[test]
    fn highlighted_text_is_shaded_in_word_and_painted_in_pdf() {
        let ir = parse(r##"{"version":1,"locale":"cs","kind":"worksheet","title":"Highlights","blocks":[
          {"kind":"paragraph","content":[
            {"kind":"text","text":"before "},
            {"kind":"text","text":"green","highlight":"#bbf7d0"},
            {"kind":"text","text":" between "},
            {"kind":"text","text":"pink","highlight":"FBCFE8","bold":true},
            {"kind":"text","text":" bad","highlight":"pink"}]}]}"##);
        let (mut doc, _) = render(&ir).unwrap();
        let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
        let paragraphs = reopened.paragraphs();
        let runs: Vec<_> = paragraphs[0].runs().collect();
        let fill = |text: &str| runs.iter().find(|run| run.text() == text).and_then(|run| run.shading_fill().map(str::to_string));
        assert_eq!(fill("green").as_deref(), Some("BBF7D0"));
        assert_eq!(fill("pink").as_deref(), Some("FBCFE8"));
        assert_eq!(fill("before "), None);
        assert_eq!(fill(" bad"), None);
        let layout = reopened.layout().unwrap();
        let mut fills = Vec::new();
        for page in &layout.layout.pages {
            oxml_layout::walk(&page.elements, &mut |element, _| {
                if let oxml_layout::PositionedElement::FilledRect { color, .. } = element {
                    fills.push(*color);
                }
            });
        }
        assert!(fills.contains(&oxml_layout::Color::from_hex("BBF7D0")), "{fills:?}");
        assert!(fills.contains(&oxml_layout::Color::from_hex("FBCFE8")), "{fills:?}");
    }

    #[test]
    fn highlighted_tokens_survive_docx_round_trip_and_pdf_layout() {
        let ir = parse(r##"{"version":1,"locale":"en","kind":"worksheet","title":"Tokens","blocks":[
          {"kind":"paragraph","style":"code","content":[
            {"kind":"text","text":"let","color":"#D73A49","bold":true},
            {"kind":"text","text":"\tvalue = ","color":"#005CC5"},
            {"kind":"text","text":"1;\n","color":"#005CC5"},
            {"kind":"text","text":"// comment","color":"#6A737D","italic":true},
            {"kind":"break"}]}]}"##);
        let (mut doc, _) = render(&ir).unwrap();
        let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
        let paragraphs = reopened.paragraphs();
        let code = &paragraphs[0];
        assert_eq!(code.text(), "let value = 1;\n// comment");
        let runs: Vec<_> = code.runs().collect();
        assert_eq!(runs[0].color(), Some("D73A49"));
        assert_eq!(runs[0].bold_value(), Some(true));
        assert_eq!(runs[1].color(), Some("005CC5"));
        assert_eq!(runs[1].bold_value(), Some(false));
        assert_eq!(runs[3].color(), Some("6A737D"));
        assert_eq!(runs[3].italic_value(), Some(true));
        let layout = reopened.layout().unwrap();
        let mut saw_keyword = false;
        let mut saw_comment = false;
        for page in &layout.layout.pages {
            oxml_layout::walk(&page.elements, &mut |element, _| {
                if let oxml_layout::PositionedElement::Text(run) = element {
                    if run.text == "let" {
                        saw_keyword = true;
                        assert!(run.bold);
                        assert_eq!(run.color, oxml_layout::Color { r: 215.0 / 255.0, g: 58.0 / 255.0, b: 73.0 / 255.0, a: 1.0 });
                    }
                    if run.text.contains("comment") {
                        saw_comment = true;
                        assert!(run.italic);
                        assert_eq!(run.color, oxml_layout::Color { r: 106.0 / 255.0, g: 115.0 / 255.0, b: 125.0 / 255.0, a: 1.0 });
                    }
                }
            });
        }
        assert!(saw_keyword && saw_comment);
        assert!(reopened.to_pdf().unwrap().starts_with(b"%PDF"));
        assert_eq!(token_color("#bad-value"), None);
    }

    #[test]
    fn long_code_blocks_paginate_without_losing_source_lines() {
        let source = (0..120).map(|i| format!("    print({i})\n")).collect::<String>();
        let ir = parse(&serde_json::json!({
            "version": 1, "locale": "en", "kind": "worksheet", "title": "Code",
            "blocks": [{ "kind": "paragraph", "style": "code", "content": [{ "kind": "text", "text": source, "code": true }] }]
        }).to_string());
        let (doc, _) = render(&ir).unwrap();
        assert!(doc.layout().unwrap().layout.pages.len() > 1);
        assert_eq!(doc.paragraphs()[0].text(), source.trim_end_matches('\n'));
    }

    #[test]
    fn legacy_prompt_code_lines_become_blocks_but_inline_identifiers_do_not() {
        let ir = parse(r#"{"version":1,"locale":"en","kind":"worksheet","title":"Code","blocks":[
          {"kind":"task","number":1,"prompt":[{"kind":"text","text":"Read:"},{"kind":"break"},
            {"kind":"text","text":"repeat 3","code":true},{"kind":"break"},{"kind":"text","text":"    move 10","code":true},
            {"kind":"break"},{"kind":"text","text":"Value of "},{"kind":"text","text":"x","code":true},{"kind":"text","text":"?"}],"blocks":[]}] }"#);
        let (doc, _) = render(&ir).unwrap();
        let paragraphs = doc.paragraphs();
        let code = paragraphs.iter().find(|p| p.text() == "repeat 3\n    move 10").unwrap();
        assert!(code.runs().all(|r| !r.is_bold()));
        assert!(paragraphs.iter().any(|p| p.text() == "Value of x?"));
    }

    #[test]
    fn exported_docx_retains_modern_word_compatibility_after_reopen() {
        let (mut doc, _) = render(&sample_test()).expect("render");
        let reopened = Document::from_bytes(&doc.to_bytes().expect("DOCX bytes"))
            .expect("reopen DOCX");
        let settings: Vec<_> = reopened.compatibility_settings().iter()
            .filter(|setting| setting.name == "compatibilityMode"
                && setting.uri == "http://schemas.microsoft.com/office/word")
            .collect();
        assert_eq!(settings.len(), 1);
        assert_eq!(settings[0].value, "15");
    }

    #[test]
    fn app_version_parses_as_a_number_in_every_locale() {
        // Word reads docProps/app.xml AppVersion with the user's regional
        // format. A semver value ("0.14.0") made Word on cs-CZ/sk-SK/pl-PL
        // refuse every export with error 5121 while en-US opened it.
        let (mut doc, _) = render(&sample_test()).unwrap();
        let bytes = doc.to_bytes().unwrap();
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let mut app = String::new();
        std::io::Read::read_to_string(&mut archive.by_name("docProps/app.xml").unwrap(), &mut app).unwrap();
        if let Some(start) = app.find("<AppVersion>") {
            let value = &app[start + 12..app.find("</AppVersion>").unwrap()];
            let (int, frac) = value.split_once('.').unwrap_or((value, ""));
            assert!(
                int.len() == 2 && frac.len() == 4 && int.bytes().chain(frac.bytes()).all(|b| b.is_ascii_digit()),
                "AppVersion must be XX.YYYY, got {value:?}"
            );
        }
    }

    #[test]
    fn emoji_font_is_embedded_only_when_some_text_needs_it() {
        // ZIP entry names are stored uncompressed, so the part path is visible in the bytes.
        fn has_embedded_font(ir: &PrintDocument) -> (bool, usize) {
            let (mut doc, _) = render(ir).unwrap();
            let bytes = doc.to_bytes().unwrap();
            (bytes.windows(11).any(|w| w == b"word/fonts/"), bytes.len())
        }
        let (plain, plain_size) = has_embedded_font(&sample_test());
        assert!(!plain, "a sheet without emoji must not carry the emoji font");
        assert!(plain_size < 100_000, "plain sheet is {plain_size} bytes");

        let emoji = parse(&serde_json::json!({
            "version": 1, "locale": "cs", "kind": "worksheet", "title": "Emoji",
            "blocks": [{ "kind": "paragraph", "content": [{ "kind": "text", "text": "Hotovo ✅" }] }]
        }).to_string());
        assert!(has_embedded_font(&emoji).0, "emoji text needs the embedded font");

        // Titles and footers count too, not only body text.
        let footer_only = parse(&serde_json::json!({
            "version": 1, "locale": "cs", "kind": "worksheet", "title": "Rozvrh 📚",
            "footer": { "left": "Rozvrh 📚" },
            "blocks": [{ "kind": "paragraph", "content": [{ "kind": "text", "text": "Bez emoji" }] }]
        }).to_string());
        assert!(has_embedded_font(&footer_only).0);
    }

    #[test]
    fn emoji_cards_have_real_glyphs_after_docx_round_trip() {
        let ir = parse(&serde_json::json!({
            "version": 1, "locale": "sk", "kind": "print", "title": "Emoji",
            "blocks": [{ "kind": "cards", "columns": 3, "heightMm": 52, "items": [
                { "parts": [{ "blocks": [{ "kind": "paragraph", "content": [
                    { "kind": "text", "text": "Slovenský jazyk 📚 📖 ✍️ 📝" },
                    { "kind": "text", "text": "🇸🇰 🇬🇧 🗺️ 🧭 👩‍🏫 👍🏽 1️⃣", "bold": true }
                ] }] }] }
            ] }]
        }).to_string());
        let (mut doc, _) = render(&ir).unwrap();
        let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
        for document in [&doc, &reopened] {
            let result = document.layout().unwrap();
            assert!(result.layout.fonts.iter().any(|font| font.family.replace(' ', "") == "NotoEmoji"),
                "fonts: {:?}", result.layout.fonts.iter().map(|font| &font.family).collect::<Vec<_>>());
            let mut runs = 0;
            for page in &result.layout.pages {
                oxml_layout::walk(&page.elements, &mut |element, _| {
                    if let oxml_layout::PositionedElement::Text(run) = element {
                        runs += 1;
                        assert!(!run.glyph_ids.contains(&0), "missing glyph in {:?}", run.text);
                    }
                });
            }
            assert!(runs > 0);
        }
    }

    #[test]
    fn html_css_source_round_trips_and_word_uses_only_its_fallback() {
        let source = "<section class='board'>Authored source</section>";
        let css = ":root{--c:red}.board{display:grid}.board::before{content:'label'}";
        let ir = parse(&serde_json::json!({
            "version": 1, "locale": "cs", "kind": "worksheet", "title": "Custom",
            "presentation": { "kind": "html", "html": "<!DOCTYPE html><p>Selectable PDF</p>" },
            "blocks": [{ "kind": "html", "html": source, "css": css, "audience": "student",
                "fallback": [{ "kind": "paragraph", "content": [{ "kind": "text", "text": "Prepared Word fallback" }] }]
            }]
        }).to_string());
        let round_trip = serde_json::to_value(&ir).unwrap();
        assert_eq!(round_trip["blocks"][0]["html"], source);
        assert_eq!(round_trip["blocks"][0]["css"], css);
        let (mut document, _) = render(&ir).unwrap();
        let bytes = document.to_bytes().unwrap();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let mut xml = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("word/document.xml").unwrap(), &mut xml).unwrap();
        assert!(xml.contains("Prepared Word fallback"));
        assert!(!xml.contains("Authored source"));
        let missing = parse(&serde_json::json!({
            "version": 1, "locale": "cs", "kind": "worksheet", "title": "Custom",
            "blocks": [{ "kind": "html", "html": source, "fallback": [] }]
        }).to_string());
        assert!(render(&missing).err().unwrap().contains("prepared Word fallback"));
    }

    #[test]
    fn html_inlines_keep_native_word_text_marks_and_math() {
        let ir = parse(&serde_json::json!({
            "version": 1, "locale": "cs", "kind": "activity", "title": "Inline HTML",
            "blocks": [{ "kind": "html", "html": "<p>Styled paragraph</p>", "fragment": true,
                "fallback": [{ "kind": "paragraph", "content": [
                    { "kind": "text", "text": "Before " },
                    { "kind": "html", "html": "<span style='background:gold'>Authored source</span>", "audience": "teacher", "marks": { "bold": true },
                        "fallback": [{ "kind": "text", "text": "Editable fallback", "bold": true },
                            { "kind": "math", "tex": "x^2" }] },
                    { "kind": "text", "text": " after" }
                ] }]
            }]
        }).to_string());
        let round_trip = serde_json::to_value(&ir).unwrap();
        assert_eq!(round_trip["blocks"][0]["fragment"], true);
        assert_eq!(round_trip["blocks"][0]["fallback"][0]["content"][1]["audience"], "teacher");
        assert_eq!(round_trip["blocks"][0]["fallback"][0]["content"][1]["marks"]["bold"], true);
        let (mut doc, _) = render(&ir).unwrap();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(doc.to_bytes().unwrap())).unwrap();
        let mut xml = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("word/document.xml").unwrap(), &mut xml).unwrap();
        for expected in ["Before", "Editable fallback", "after", "<w:b", "<m:oMath"] {
            assert!(xml.contains(expected), "missing {expected}");
        }
        assert!(!xml.contains("Authored source"));
    }

    fn parse(json: &str) -> PrintDocument {
        serde_json::from_str(json).expect("valid IR")
    }

    /// A short test sheet: title, meta line, name fields, one closed and one
    /// open task. Small enough for one page.
    fn sample_test() -> PrintDocument {
        parse(
            r##"{
              "version": 1, "locale": "cs", "kind": "test", "title": "Zlomky",
              "footer": { "left": "Zlomky  ·  Skupina A", "pageNumbers": true, "pageNumberFormat": "Strana {page} / {pages}" },
              "blocks": [
                { "kind": "heading", "level": 1, "content": [{ "kind": "text", "text": "Zlomky" }], "kicker": "Test  ·  Matematika", "meta": "Skupina A" },
                { "kind": "paragraph", "style": "small", "content": [{ "kind": "text", "text": "Čas: 15 min", "tone": "muted" }] },
                { "kind": "fields", "items": [{ "label": "Jméno", "widthMm": 52 }, { "label": "Třída", "widthMm": 22 }, { "label": "Body", "widthMm": 22, "value": " / 5" }] },
                { "kind": "rule", "tone": "accent" },
                { "kind": "task", "number": 1, "points": "2 b.", "prompt": [{ "kind": "text", "text": "Kolik je " }, { "kind": "math", "tex": "\\frac{1}{2} + \\frac{1}{4}" }, { "kind": "text", "text": "?" }],
                  "blocks": [{ "kind": "options", "columns": 2, "reveal": false, "items": [
                    { "label": "A", "content": [{ "kind": "math", "tex": "\\frac{2}{6}" }], "correct": false },
                    { "label": "B", "content": [{ "kind": "math", "tex": "\\frac{3}{4}" }], "correct": true },
                    { "label": "C", "content": [{ "kind": "text", "text": "1" }], "correct": false } ] }] },
                { "kind": "task", "number": 2, "points": "3 b.", "prompt": [{ "kind": "text", "text": "Vysvětli, co je smíšené číslo." }],
                  "blocks": [{ "kind": "answerLines", "lines": 3 }] }
              ]
            }"##,
        )
    }


    #[test]
    fn answer_lines_rule_every_line_not_only_the_group() {
        let (mut doc, _) = render(&sample_test()).unwrap();
        let bytes = doc.to_bytes().unwrap();
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let mut xml = String::new();
        std::io::Read::read_to_string(&mut archive.by_name("word/document.xml").unwrap(), &mut xml)
            .unwrap();
        // The sample's three write-in lines each carry a between edge.
        assert!(xml.matches("<w:between ").count() >= 3, "{}", xml.matches("<w:between ").count());
    }

    #[test]
    fn theme_colours_expand_shorthand_and_reject_invalid_ooxml_values() {
        for (input, expected) in [("#abc", "AABBCC"), ("abc", "AABBCC"), (" #12aB34 ", "12AB34")] {
            let mut ir = sample_test();
            ir.theme = Some(crate::ir::Theme { accent: Some(input.to_string()) });
            assert_eq!(Ctx::new(&ir).unwrap().accent, expected);
            let (mut doc, _) = render(&ir).unwrap();
            Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
        }
        for input in ["", "##123456", "red", "12345", "12345678", "GGGGGG", "🟦"] {
            let mut ir = sample_test();
            ir.theme = Some(crate::ir::Theme { accent: Some(input.to_string()) });
            let Err(error) = render(&ir) else { panic!("accepted invalid colour {input}"); };
            assert!(error.contains("theme accent"), "{error}");
        }
    }

    #[test]
    fn card_assets_are_collected_through_nested_blocks() {
        let ir = parse(&serde_json::json!({
            "version": 1, "locale": "en", "kind": "activity", "title": "Cards",
            "blocks": [{ "kind": "cards", "columns": 1, "items": [{ "parts": [{ "blocks": [
                { "kind": "panel", "variant": "plain", "blocks": [
                    { "kind": "image", "image": { "data": PIXEL_PNG_B64, "mime": "image/png" } }
                ] },
                { "kind": "paragraph", "content": [{ "kind": "link", "href": "https://example.com", "text": "Link" }] }
            ] }] }] }]
        }).to_string());
        let (mut doc, report) = render(&ir).unwrap();
        assert!(report.warnings.is_empty());
        assert_eq!(doc.images().len(), 1);
        let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
        assert_eq!(reopened.images().len(), 1);
        let tables = reopened.tables();
        let cell = tables[0].cell(0, 0).unwrap();
        let links: Vec<_> = cell.paragraphs().flat_map(|p| {
            p.hyperlink_spans().into_iter()
                .filter_map(|(_, _, id)| id.and_then(|id| reopened.hyperlink_url(id)))
                .collect::<Vec<_>>()
        }).collect();
        assert_eq!(links, ["https://example.com"]);
    }

    #[test]
    fn table_spans_consume_covered_cells_without_losing_following_content() {
        for spans in [[2, 1], [1, 2], [2, 2], [0, 1]] {
            let row: Vec<_> = spans.iter().enumerate().map(|(i, span)| serde_json::json!({
                "colSpan": span, "blocks": [{ "kind": "paragraph", "content": [{ "kind": "text", "text": format!("cell {i}") }] }]
            })).collect();
            let ir = parse(&serde_json::json!({
                "version": 1, "locale": "en", "kind": "test", "title": "Spans",
                "blocks": [{ "kind": "table", "rows": [row] }]
            }).to_string());
            let (mut doc, _) = render(&ir).unwrap();
            let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
            let tables = reopened.tables();
            let table = &tables[0];
            let row = table.row(0).unwrap();
            assert_eq!(row.cell_count(), 2, "spans {spans:?}");
            assert_eq!(table.column_count(), spans.iter().map(|s| (*s).max(1) as usize).sum::<usize>());
            for (i, span) in spans.iter().enumerate() {
                let cell = row.cell(i).unwrap();
                assert_eq!(cell.grid_span().unwrap_or(1), (*span).max(1));
                assert!(cell.text().contains(&format!("cell {i}")));
            }
        }
    }

    #[test]
    fn renders_a_test_sheet_onto_one_page() {
        let (doc, report) = render(&sample_test()).expect("render");
        assert!(report.warnings.is_empty(), "warnings: {:?}", report.warnings);
        let layout = doc.layout().expect("layout");
        assert_eq!(layout.layout.pages.len(), 1);
        let texts: Vec<String> = doc.paragraphs().iter().map(|p| p.text()).collect();
        assert!(texts.iter().any(|t| t.contains("Zlomky") && t.contains("Skupina A")), "title missing: {texts:?}");
        assert!(texts.iter().any(|t| t.starts_with("1.") && t.contains("2 b.")), "task 1 missing: {texts:?}");
        // Name fields and the two-column options both render as tables.
        let tables = doc.tables();
        assert_eq!(tables.len(), 2, "fields + options");
        let fields: String = (0..tables[0].column_count()).filter_map(|c| tables[0].cell(0, c)).map(|c| c.text()).collect();
        assert!(fields.contains("Jméno") && fields.contains("Body") && fields.contains("/ 5"), "fields: {fields:?}");
        assert_eq!(tables[1].row_count(), 2, "three options in two columns");
        // Office Math is not part of `text()`; the paragraph must carry the equations.
        let prompt = doc.paragraphs().into_iter().find(|p| p.text().starts_with("1.")).unwrap();
        assert_eq!(prompt.equations().count(), 1);
    }

    #[test]
    fn mathml_and_latex_fractions_remain_editable_after_docx_round_trip() {
        let ir = parse(
            r#"{
            "version": 1, "locale": "cs", "kind": "lesson", "title": "Math",
            "blocks": [{ "kind": "paragraph", "content": [
                { "kind": "math", "tex": "\\frac{3}{10}" },
                { "kind": "text", "text": " + " },
                { "kind": "math", "tex": "\\frac{4}{10}", "mathml": "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mfrac><mn>4</mn><mn>10</mn></mfrac></math>" },
                { "kind": "text", "text": " = " },
                { "kind": "math", "tex": "\\frac{7}{10}", "mathml": "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mfrac><mn>7</mn><mn>10</mn></mfrac></math>" }
            ] }]
        }"#,
        );
        let (mut doc, report) = render(&ir).expect("render");
        assert!(report.warnings.is_empty(), "{:?}", report.warnings);
        let reopened =
            Document::from_bytes(&doc.to_bytes().expect("DOCX bytes")).expect("reopen DOCX");
        let equation_xml = |document: &Document| -> Vec<String> {
            document
                .paragraphs()
                .iter()
                .flat_map(|p| {
                    p.equations()
                        .map(|eq| {
                            let xml = String::from_utf8(eq.to_xml().expect("OMML")).unwrap();
                            // Reopening retains additional inherited namespace declarations
                            // on oMath. Compare the complete equation body instead.
                            xml.split_once('>').expect("oMath root").1.to_owned()
                        })
                        .collect::<Vec<_>>()
                })
                .collect()
        };
        let original = equation_xml(&doc);
        assert_eq!(original.len(), 3);
        assert_eq!(equation_xml(&reopened), original);
        for xml in original {
            assert!(xml.contains("<m:f>"), "native fraction missing: {xml}");
            assert!(xml.contains("<m:num>") && xml.contains("<m:den>"));
        }
        assert_eq!(
            reopened
                .layout()
                .expect("reopened layout")
                .layout
                .pages
                .len(),
            1
        );
        assert!(reopened.to_pdf().expect("PDF").starts_with(b"%PDF"));
    }

    #[test]
    fn checkmark_math_has_real_glyphs_and_stays_editable_after_docx_round_trip() {
        for symbol in ["✓", "&#x2713;"] {
            let ir = parse(&serde_json::json!({
                "version": 1, "locale": "cs", "kind": "lesson", "title": "Self assessment",
                "blocks": [{ "kind": "paragraph", "content": [
                    { "kind": "text", "text": "Ovladam " },
                    { "kind": "math", "tex": "\\checkmark", "mathml": format!("<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mi mathvariant=\"normal\">{symbol}</mi></math>") },
                    { "kind": "text", "text": ", fraction " },
                    { "kind": "math", "tex": "\\frac{1}{2}" }
                ] }]
            }).to_string());
            let (mut doc, report) = render(&ir).unwrap();
            assert!(report.warnings.is_empty(), "{:?}", report.warnings);
            let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
            for document in [&doc, &reopened] {
                assert_eq!(document.paragraphs().iter().map(|p| p.equations().count()).sum::<usize>(), 2);
                let layout = document.layout().unwrap();
                let problems = layout_problems(&layout.layout.diagnostics);
                assert!(problems.is_empty(), "{problems:?}");
                let mut found = false;
                for page in &layout.layout.pages {
                    oxml_layout::walk(&page.elements, &mut |element, _| {
                        if let oxml_layout::PositionedElement::Text(run) = element {
                            assert!(!run.glyph_ids.contains(&0), "missing glyph in {:?}", run.text);
                            if run.text.contains('✓') { found = true; }
                        }
                    });
                }
                assert!(found, "checkmark disappeared");
                assert!(document.to_pdf().unwrap().starts_with(b"%PDF"));
            }
        }
    }

    #[test]
    fn unavailable_math_glyph_preserves_the_formula_and_exports_the_other_equations() {
        let ir = parse(&serde_json::json!({
            "version": 1, "locale": "en", "kind": "test", "title": "Missing glyph",
            "blocks": [{ "kind": "paragraph", "content": [
                { "kind": "math", "tex": "\\text{unavailable}", "mathml": "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mi>&#x10FFFF;</mi></math>" },
                { "kind": "math", "tex": "\\frac{1}{2}" }
            ] }]
        }).to_string());
        let (mut doc, report) = render(&ir).unwrap();
        assert_eq!(report.warnings.len(), 1);
        assert!(report.warnings[0].contains("unavailable glyph"), "{:?}", report.warnings);
        let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
        for document in [&doc, &reopened] {
            assert!(document.paragraphs().iter().any(|p| p.text().contains("\\text{unavailable}")));
            assert_eq!(document.paragraphs().iter().map(|p| p.equations().count()).sum::<usize>(), 1);
            assert!(layout_problems(&document.layout().unwrap().layout.diagnostics).is_empty());
            assert!(document.to_pdf().unwrap().starts_with(b"%PDF"));
        }
    }

    #[test]
    fn symbol_font_is_embedded_only_when_needed_in_text_or_equations() {
        let sample = |content| parse(&serde_json::json!({
            "version": 1, "locale": "cs", "kind": "lesson", "title": "Symbols", "blocks": [{ "kind": "paragraph", "content": content }]
        }).to_string());
        for content in [
            serde_json::json!([{ "kind": "text", "text": "Plain text" }]),
            serde_json::json!([{ "kind": "math", "tex": "\\frac{1}{2}" }]),
        ] {
            let (mut doc, _) = render(&sample(content)).unwrap();
            assert!(!doc.to_bytes().unwrap().windows(11).any(|w| w == b"word/fonts/"));
        }
        let (mut doc, _) = render(&sample(serde_json::json!([{ "kind": "text", "text": "Plain ✓ text" }]))).unwrap();
        assert!(doc.to_bytes().unwrap().windows(11).any(|w| w == b"word/fonts/"));
        let layout = doc.layout().unwrap();
        for page in &layout.layout.pages {
            oxml_layout::walk(&page.elements, &mut |element, _| {
                if let oxml_layout::PositionedElement::Text(run) = element {
                    assert!(!run.glyph_ids.contains(&0), "missing glyph in {:?}", run.text);
                }
            });
        }
    }

    #[test]
    fn invalid_or_lossy_equations_preserve_text_and_allow_docx_and_pdf_export() {
        for (tex, mathml) in [
            (r"\frac{1}{", None),
            (r"\unknowncommand{x}", None),
            (r"\Uzivatel", None),
            (r"x", Some("<math><mfrac>")),
            (r"\boxed{x}", Some(r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><menclose notation="circle"><mi>x</mi></menclose></math>"#)),
            (r"\\frac{5}{6}", Some(r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mspace linebreak="newline"/><mi>f</mi><mi>r</mi><mi>a</mi><mi>c</mi><mn>56</mn></math>"#)),
        ] {
            let mut inline = serde_json::json!({ "kind": "math", "tex": tex });
            if let Some(mathml) = mathml { inline["mathml"] = mathml.into(); }
            let ir = parse(&serde_json::json!({
                "version": 1, "locale": "en", "kind": "test", "title": "Invalid math",
                "blocks": [{ "kind": "paragraph", "content": [{ "kind": "text", "text": "Before " }, inline, { "kind": "math", "tex": "\\frac{1}{2}" }, { "kind": "text", "text": " after" }] }],
            }).to_string());
            let (mut doc, report) = render(&ir).expect("fallback render");
            assert!(!report.warnings.is_empty(), "missing warning for {tex}");
            let reopened = Document::from_bytes(&doc.to_bytes().expect("DOCX")).expect("reopen");
            let paragraphs = reopened.paragraphs();
            assert!(paragraphs.iter().any(|p| p.text().contains(&format!("Before {tex}")) && p.text().contains(" after")));
            assert_eq!(paragraphs.iter().map(|p| p.equations().count()).sum::<usize>(), 1);
            assert!(reopened.to_pdf().expect("PDF").starts_with(b"%PDF"));
        }
    }

    #[test]
    fn short_tasks_are_chained_with_keep_with_next_but_release_the_last_line() {
        let (doc, _) = render(&sample_test()).expect("render");
        let keeps: Vec<(String, bool)> = doc.paragraphs().iter().map(|p| (p.text(), p.keep_with_next_value().unwrap_or(false))).collect();
        let prompt2 = keeps.iter().position(|(t, _)| t.starts_with("2.")).expect("task 2 prompt");
        assert!(keeps[prompt2].1, "prompt keeps with its answer lines");
        // The three ruled lines chain; the trailing gap paragraph releases the
        // chain so the following task is not dragged along.
        let lines: Vec<bool> = keeps[prompt2 + 1..prompt2 + 5].iter().map(|(_, k)| *k).collect();
        assert_eq!(lines, vec![true, true, true, false], "{:?}", &keeps[prompt2..prompt2 + 5]);
        // Task 1 (prompt + options table) also keeps its prompt with the table.
        let prompt1 = keeps.iter().position(|(t, _)| t.starts_with("1.")).expect("task 1 prompt");
        assert!(keeps[prompt1].1);
    }

    /// 1×1 transparent PNG.
    const PIXEL_PNG_B64: &str = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWNgYGD4DwABBAEAHnOcQAAAAABJRU5ErkJggg==";

    #[test]
    fn a_watermark_is_drawn_at_the_footer_s_right_end_on_every_page() {
        let mut ir = sample_test();
        ir.watermark = Some(serde_json::from_str(&format!(
            r#"{{ "image": {{ "data": "{PIXEL_PNG_B64}", "mime": "image/png", "alt": "Brand" }}, "widthMm": 20 }}"#
        )).unwrap());
        let (doc, report) = render(&ir).expect("render");
        assert!(report.warnings.is_empty(), "warnings: {:?}", report.warnings);

        let page = doc.layout_page(0).expect("layout").expect("one page");
        let mut footer_images = Vec::new();
        let mut page_number_x = None;
        oxml_layout::walk(&page.elements, &mut |element, transform| match element {
            oxml_layout::PositionedElement::Image { rect, .. } if transform.f + rect.y > page.height * 0.85 => {
                footer_images.push((transform.e + rect.x, rect.width));
            }
            oxml_layout::PositionedElement::Text(run) if transform.f + run.origin.y > page.height * 0.85 && run.field_kind.is_some() => {
                page_number_x = Some(transform.e + run.origin.x);
            }
            _ => {}
        });
        let [(mark_x, mark_w)] = footer_images[..] else { panic!("expected one footer picture, got {footer_images:?}") };
        assert!((mark_w - 20.0 * 72.0 / 25.4).abs() < 0.5, "20 mm wide: {mark_w}");
        let right_margin_x = page.width - t::MARGINS_MM[1] * 72.0 / 25.4;
        assert!((mark_x + mark_w - right_margin_x).abs() < 1.0, "flush with the right margin: {mark_x} + {mark_w} vs {right_margin_x}");
        let page_number_x = page_number_x.expect("page number field in the footer");
        assert!(page_number_x < mark_x - FOOTER_MARK_GAP_MM * 72.0 / 25.4 * 0.9, "page number sits left of the mark: {page_number_x} vs {mark_x}");
    }

    fn part_xml(ir: &PrintDocument, prefix: &str) -> Option<String> {
        let (mut doc, report) = render(ir).expect("render");
        assert!(report.warnings.is_empty(), "warnings: {:?}", report.warnings);
        let bytes = doc.to_bytes().unwrap();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap();
        let name = (0..zip.len())
            .map(|i| zip.by_index(i).unwrap().name().to_string())
            .find(|name| name.starts_with(prefix))?;
        let mut xml = String::new();
        std::io::Read::read_to_string(&mut zip.by_name(&name).unwrap(), &mut xml).unwrap();
        Some(xml)
    }

    fn footer_xml(ir: &PrintDocument) -> String {
        part_xml(ir, "word/footer").expect("a footer part")
    }

    fn header_xml(ir: &PrintDocument) -> String {
        part_xml(ir, "word/header").expect("a header part")
    }

    #[test]
    fn header_and_footer_rules_are_off_by_default_and_opt_in() {
        let mark = format!(r#"{{ "image": {{ "data": "{PIXEL_PNG_B64}", "mime": "image/png", "alt": "Brand" }} }}"#);
        let mut ir = sample_test();
        ir.watermark = Some(serde_json::from_str(&mark).unwrap());
        let xml = footer_xml(&ir);
        assert!(!xml.contains("w:pBdr"), "default footer has no hairline: {xml}");
        assert!(xml.contains("<w:drawing>"), "the mark stays: {xml}");

        // Opt-in footer rule:
        let ir_rule = parse(&format!(
            r#"{{ "version": 1, "locale": "cs", "kind": "worksheet", "title": "S čárou",
                 "footer": {{ "pageNumbers": true, "rule": true }}, "watermark": {mark},
                 "blocks": [{{ "kind": "paragraph", "content": [{{ "kind": "text", "text": "Text." }}] }}] }}"#
        ));
        let xml = footer_xml(&ir_rule);
        assert!(xml.contains("<w:pBdr>") && xml.contains("<w:top "), "opt-in footer rule: {xml}");

        // Explicit rule: false with watermark:
        let mut ir_no_rule = parse(&format!(
            r#"{{ "version": 1, "locale": "cs", "kind": "worksheet", "title": "Bez čáry",
                 "footer": {{ "pageNumbers": false, "rule": false }}, "watermark": {mark},
                 "blocks": [{{ "kind": "paragraph", "content": [{{ "kind": "text", "text": "Text." }}] }}] }}"#
        ));
        let xml = footer_xml(&ir_no_rule);
        assert!(!xml.contains("w:pBdr"), "no border: {xml}");
        assert!(xml.contains("<w:drawing>"), "the mark stays: {xml}");

        // Watermark with footer: None still has no hairline and no page numbers:
        ir_no_rule.footer = None;
        let xml = footer_xml(&ir_no_rule);
        assert!(!xml.contains("w:pBdr"), "watermark-only footer has no border: {xml}");
        assert!(!xml.contains("PAGE"), "watermark-only footer has no page numbers by default: {xml}");

        // Header rule is off by default and opt-in with rule: true:
        let ir_hdr = parse(r#"{
            "version": 1, "locale": "cs", "kind": "worksheet", "title": "Hlavička",
            "header": { "left": "Matematika", "right": "7.A" },
            "blocks": [{ "kind": "paragraph", "content": [{ "kind": "text", "text": "Text." }] }]
        }"#);
        let xml = header_xml(&ir_hdr);
        assert!(!xml.contains("w:pBdr"), "default header has no hairline: {xml}");

        let ir_hdr_rule = parse(r#"{
            "version": 1, "locale": "cs", "kind": "worksheet", "title": "Hlavička s čárou",
            "header": { "left": "Matematika", "right": "7.A", "rule": true },
            "blocks": [{ "kind": "paragraph", "content": [{ "kind": "text", "text": "Text." }] }]
        }"#);
        let xml = header_xml(&ir_hdr_rule);
        assert!(xml.contains("<w:pBdr>") && xml.contains("<w:bottom "), "opt-in header rule: {xml}");
    }

    #[test]
    fn omitting_header_and_footer_emits_no_parts_and_zeroes_pgmar_distances() {
        for ir_json in [
            r#"{"version":1,"locale":"cs","kind":"test","title":"Clean","blocks":[{"kind":"paragraph","content":[{"kind":"text","text":"Obsah."}]}]}"#,
            r#"{"version":1,"locale":"cs","kind":"test","title":"Clean","footer":{},"blocks":[{"kind":"paragraph","content":[{"kind":"text","text":"Obsah."}]}]}"#,
        ] {
            let ir = parse(ir_json);
            assert!(part_xml(&ir, "word/footer").is_none(), "no footer part when omitted: {ir_json}");
            assert!(part_xml(&ir, "word/header").is_none(), "no header part when omitted: {ir_json}");
            let (mut doc, report) = render(&ir).expect("render");
            assert!(report.warnings.is_empty(), "{:?}", report.warnings);
            let xml = document_xml(&mut doc);
            let start = xml.find("<w:pgMar").expect("w:pgMar");
            let pg_mar = &xml[start..start + xml[start..].find('>').unwrap() + 1];
            assert!(pg_mar.contains(r#"w:header="0""#), "expected w:header=\"0\" in {pg_mar}");
            assert!(pg_mar.contains(r#"w:footer="0""#), "expected w:footer=\"0\" in {pg_mar}");
        }
    }

    #[test]
    fn invalid_page_margins_warn_and_fall_back_to_defaults() {
        for bad in [[-5.0, 10.0, 10.0, 10.0], [10.0, 100.0, 10.0, 100.0], [150.0, 10.0, 150.0, 10.0]] {
            let ir = parse(&serde_json::json!({
                "version": 1, "locale": "cs", "kind": "test", "title": "Margins",
                "page": { "marginsMm": bad },
                "blocks": [para("Obsah.")]
            }).to_string());
            let (mut doc, report) = render(&ir).expect("render");
            assert_eq!(report.warnings.len(), 1, "expected warning for {bad:?}: {:?}", report.warnings);
            assert!(report.warnings[0].contains("marginsMm"), "{:?}", report.warnings);
            let xml = document_xml(&mut doc);
            let expected_top = (t::MARGINS_MM[0] * 56.6929).round() as i64;
            assert!(xml.contains(&format!(r#"w:top="{expected_top}""#)), "fallback top margin in {xml}");
        }
    }

    #[test]
    fn task_with_large_spacer_does_not_over_chain_keep_with_next() {
        let ir = sheet(serde_json::json!([
            { "kind": "spacer", "heightMm": 240 },
            { "kind": "task", "number": 1,
              "prompt": [{ "kind": "text", "text": "ZADANI" }],
              "blocks": [
                para("PRVNI"),
                { "kind": "spacer", "heightMm": 26 },
                para("DRUHA")
              ] }
        ]));
        let (doc, report) = render(&ir).expect("render");
        assert!(report.warnings.is_empty(), "{:?}", report.warnings);
        let keeps: Vec<(String, bool)> = doc.paragraphs().iter()
            .map(|p| (p.text(), p.keep_with_next_value().unwrap_or(false)))
            .collect();
        let prompt = keeps.iter().position(|(t, _)| t.starts_with("1.")).expect("task prompt");
        assert!(keeps[prompt].1, "task prompt must keep with next so it is never orphaned");
        // Body blocks (first paragraph, 26 mm spacer, second paragraph) exceed KEEP_TASK_CHARS
        // and must not be chained together.
        assert!(!keeps[prompt + 1].1, "first body paragraph should not force keepNext: {:?}", &keeps[prompt..]);
        assert!(!keeps[prompt + 2].1, "26 mm spacer should not force keepNext: {:?}", &keeps[prompt..]);
        assert!(!keeps[prompt + 3].1, "second body paragraph should not force keepNext: {:?}", &keeps[prompt..]);
        // Prompt and first body line stay together on page 0 while the second part breaks naturally to page 1.
        assert_eq!(page_of(&doc, "ZADANI"), 0);
        assert_eq!(page_of(&doc, "PRVNI"), 0);
        assert_eq!(page_of(&doc, "DRUHA"), 1);
    }

    #[test]
    fn gallery_and_option_images_respect_both_height_limits() {
        let image = |height| serde_json::json!({
            "mime": "image/png", "measure": {"width": 1000, "height": 2000},
            "maxHeightMm": height
        });
        let ir = parse(&serde_json::json!({
            "version": 1, "locale": "sk", "kind": "test", "title": "Images",
            "blocks": [
                {"kind": "gallery", "images": [image(10)]},
                {"kind": "gallery", "images": [image(10), image(120)]},
                {"kind": "options", "items": [
                    {"label": "A", "content": [], "image": image(10)},
                    {"label": "B", "content": [], "image": image(120)}
                ]}
            ]
        }).to_string());
        let (mut doc, report) = render(&ir).unwrap();
        assert!(report.warnings.is_empty());
        let xml = document_xml(&mut doc);
        let heights: Vec<_> = xml.split("<wp:extent ").skip(1).map(|extent| {
            let cy = extent.split_once("cy=\"").unwrap().1.split('"').next().unwrap();
            cy.parse::<u64>().unwrap() / 36_000
        }).collect();
        assert_eq!(heights, [10, 10, 70, 10, 45]);
    }

    #[test]
    fn pictures_load_from_a_path_and_need_exactly_one_source() {
        let dir = std::env::temp_dir().join(format!("lyset-path-image-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let file = dir.join("pixel.png");
        std::fs::write(&file, base64::engine::general_purpose::STANDARD.decode(PIXEL_PNG_B64).unwrap()).unwrap();

        let ir = parse(&format!(
            r##"{{ "version": 1, "locale": "cs", "kind": "lesson", "title": "Obrázky", "blocks": [
                {{ "kind": "image", "image": {{ "path": {path}, "mime": "image/png" }} }},
                {{ "kind": "image", "image": {{ "data": "{PIXEL_PNG_B64}", "path": {path}, "mime": "image/png" }} }},
                {{ "kind": "image", "image": {{ "mime": "image/png" }} }},
                {{ "kind": "image", "image": {{ "path": {missing}, "mime": "image/png" }} }}
            ] }}"##,
            path = serde_json::to_string(&file).unwrap(),
            missing = serde_json::to_string(&dir.join("missing.png")).unwrap(),
        ));
        let (doc, report) = render(&ir).expect("render");
        assert_eq!(doc.images().len(), 1, "only the well-formed path picture is embedded");
        assert_eq!(report.warnings.len(), 3, "{:?}", report.warnings);
        assert!(report.warnings.iter().any(|w| w.contains("both data and path")));
        assert!(report.warnings.iter().any(|w| w.contains("neither data nor path")));
        assert!(report.warnings.iter().any(|w| w.contains("missing.png")));
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn a_broken_watermark_image_warns_but_never_blocks_the_document() {
        let mut ir = sample_test();
        ir.watermark = Some(serde_json::from_str(r#"{ "image": { "data": "not-base64!", "mime": "image/png" } }"#).unwrap());
        let (doc, report) = render(&ir).expect("render");
        assert_eq!(report.warnings.len(), 1, "{:?}", report.warnings);
        assert!(report.warnings[0].starts_with("watermark:"));
        assert_eq!(doc.layout().expect("layout").layout.pages.len(), 1);
    }

    #[test]
    fn unknown_ir_fields_are_rejected() {
        let err = serde_json::from_str::<PrintDocument>(r#"{"version":1,"locale":"cs","kind":"test","title":"x","blocks":[],"bogus":1}"#).unwrap_err();
        assert!(err.to_string().contains("bogus"));
    }

    #[test]
    fn a_long_lesson_paginates_with_repeating_footer_fields() {
        let mut blocks = String::new();
        for i in 0..40 {
            blocks.push_str(&format!(
                r#"{{ "kind": "heading", "level": 3, "content": [{{ "kind": "text", "text": "Krok {i}" }}] }},
                    {{ "kind": "paragraph", "content": [{{ "kind": "text", "text": "{}" }}] }},"#,
                "Lorem ipsum dolor sit amet, consectetur adipiscing elit. ".repeat(4)
            ));
        }
        blocks.pop();
        let ir = parse(&format!(
            r##"{{ "version": 1, "locale": "en", "kind": "lesson", "title": "Long",
                 "footer": {{ "left": "Long", "pageNumbers": true, "pageNumberFormat": "Page {{page}} / {{pages}}" }},
                 "blocks": [ {{ "kind": "heading", "level": 1, "content": [{{ "kind": "text", "text": "Long" }}], "kicker": "Lesson plan" }}, {blocks} ] }}"##
        ));
        let (doc, _) = render(&ir).expect("render");
        let layout = doc.layout().expect("layout");
        assert!(layout.layout.pages.len() >= 3, "expected several pages, got {}", layout.layout.pages.len());
        // Every step heading keeps with its paragraph so no heading is orphaned at a page bottom.
        for p in doc.paragraphs() {
            if p.text().starts_with("Krok ") {
                assert_eq!(p.keep_with_next_value(), Some(true), "heading {:?}", p.text());
            }
        }
    }
    #[test]
    fn boxed_answers_remain_editable_after_docx_reopen() {
        let ir = parse(&serde_json::json!({
            "version": 1, "locale": "en", "kind": "test", "title": "Editable boxes",
            "blocks": [{ "kind": "paragraph", "content": [
                { "kind": "math", "tex": "x", "mathml": "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mfrac><menclose notation=\"box\"><mspace width=\"1.2em\"/></menclose><mn>15</mn></mfrac></math>" },
                { "kind": "text", "text": " = " },
                { "kind": "math", "tex": "\\frac{2}{3}" }
            ] }]
        }).to_string());
        let (mut doc, report) = render(&ir).unwrap();
        assert!(report.warnings.is_empty());
        let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).unwrap();
        assert!(reopened.images().is_empty());
        let equations: Vec<_> = reopened
            .paragraphs()
            .iter()
            .flat_map(|p| {
                p.equations()
                    .map(|eq| String::from_utf8(eq.to_xml().unwrap()).unwrap())
                    .collect::<Vec<_>>()
            })
            .collect();
        assert_eq!(equations.len(), 2);
        assert!(equations[0].contains("m:borderBox"));
        assert!(!equations[0].contains("underline"));
        let layout = reopened.layout().unwrap();
        assert!(layout_problems(&layout.layout.diagnostics).is_empty());
        assert!(reopened.to_pdf().unwrap().starts_with(b"%PDF"));
    }

    /// Layout diagnostics other than the bundled metric-compatible font
    /// substitution rdocx reports for every document (Calibri as Carlito),
    /// which is expected because system fonts are disabled.
    fn layout_problems(diagnostics: &[oxml_layout::Diagnostic]) -> Vec<&str> {
        diagnostics
            .iter()
            .map(|d| d.message.as_str())
            .filter(|m| !(m.starts_with("Font '") && m.contains("' substituted: selected '") && m.ends_with("' from the bundled tier")))
            .collect()
    }

    /// Glyphs of the only formula in a laid-out document, left to right:
    /// (character, page-space left edge, right edge, font size).
    fn formula_glyphs(document: &Document) -> Vec<(char, f64, f64, f64)> {
        let layout = document.layout().expect("layout");
        let mut glyphs = Vec::new();
        for page in &layout.layout.pages {
            oxml_layout::walk(&page.elements, &mut |element, transform| {
                // Text runs map to source text; formula glyphs do not.
                let oxml_layout::PositionedElement::Text(run) = element else { return };
                if run.source.is_some() || run.field_kind.is_some() {
                    return;
                }
                let mut x = run.origin.x;
                for (ch, advance) in run.text.chars().zip(&run.advances) {
                    let left = transform.a * x + transform.e;
                    glyphs.push((ch, left, left + transform.a * advance, run.font_size));
                    x += advance;
                }
            });
        }
        glyphs.sort_by(|a, b| a.1.total_cmp(&b.1));
        glyphs
    }

    /// Inter-atom spacing in the PDF layout matches KaTeX (TeX's atom
    /// classes, TeXbook Appendix G rules 5 and 6). Each case is the
    /// production KaTeX MathML and KaTeX's own HTML spacing: `[n]` is the
    /// space in mu (1/18 em) before a glyph, `?` skips script attachment.
    #[test]
    fn formula_spacing_follows_tex_atom_classes_like_katex() {
        let cases: &[(&str, &str, &str)] = &[
            (r"(-3; 2]", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mo stretchy="false">(</mo><mo>−</mo><mn>3</mn><mo separator="true">;</mo><mn>2</mn><mo stretchy="false">]</mo></mrow></math>"#, "( − 3 ; [3]2 ]"),
            (r"/ :(-3)", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mi mathvariant="normal">/</mi><mo>:</mo><mo stretchy="false">(</mo><mo>−</mo><mn>3</mn><mo stretchy="false">)</mo></mrow></math>"#, "/ [5]: [5]( − 3 )"),
            (r"(-\infty; -4\rangle", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mo stretchy="false">(</mo><mo>−</mo><mi mathvariant="normal">∞</mi><mo separator="true">;</mo><mo>−</mo><mn>4</mn><mo stretchy="false">⟩</mo></mrow></math>"#, "( − ∞ ; [3]− 4 ⟩"),
            (r"-3 < x", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mo>−</mo><mn>3</mn><mo>&lt;</mo><mi>x</mi></mrow></math>"#, "− 3 [5]< [5]x"),
            (r"a - b", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mi>a</mi><mo>−</mo><mi>b</mi></mrow></math>"#, "a [4]− [4]b"),
            (r"x^{-1}", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><msup><mi>x</mi><mrow><mo>−</mo><mn>1</mn></mrow></msup></mrow></math>"#, "x ?− 1"),
            (r"\{x \in \mathbb{R}; -3 < x\}", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mo stretchy="false">{</mo><mi>x</mi><mo>∈</mo><mi mathvariant="double-struck">R</mi><mo separator="true">;</mo><mo>−</mo><mn>3</mn><mo>&lt;</mo><mi>x</mi><mo stretchy="false">}</mo></mrow></math>"#, "{ x [5]∈ [5]ℝ ; [3]− 3 [5]< [5]x }"),
            (r"5 - 3x \ge 17", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mn>5</mn><mo>−</mo><mn>3</mn><mi>x</mi><mo>≥</mo><mn>17</mn></mrow></math>"#, "5 [4]− [4]3 x [5]≥ [5]1 7"),
            (r"f(-x)", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mi>f</mi><mo stretchy="false">(</mo><mo>−</mo><mi>x</mi><mo stretchy="false">)</mo></mrow></math>"#, "f ( − x )"),
            (r"[-1, 1]", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mo stretchy="false">[</mo><mo>−</mo><mn>1</mn><mo separator="true">,</mo><mn>1</mn><mo stretchy="false">]</mo></mrow></math>"#, "[ − 1 , [3]1 ]"),
            (r"-x + 1", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mo>−</mo><mi>x</mi><mo>+</mo><mn>1</mn></mrow></math>"#, "− x [4]+ [4]1"),
            (r"x = -3", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mi>x</mi><mo>=</mo><mo>−</mo><mn>3</mn></mrow></math>"#, "x [5]= [5]− 3"),
            (r"a, -3", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mi>a</mi><mo separator="true">,</mo><mo>−</mo><mn>3</mn></mrow></math>"#, "a , [3]− 3"),
            (r"x; -3", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mi>x</mi><mo separator="true">;</mo><mo>−</mo><mn>3</mn></mrow></math>"#, "x ; [3]− 3"),
            (r"K = (-5; \infty)", r#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mrow><mi>K</mi><mo>=</mo><mo stretchy="false">(</mo><mo>−</mo><mn>5</mn><mo separator="true">;</mo><mi mathvariant="normal">∞</mi><mo stretchy="false">)</mo></mrow></math>"#, "K [5]= [5]( − 5 ; [3]∞ )"),
        ];
        for (tex, mathml, expected) in cases {
            let ir = parse(&serde_json::json!({
                "version": 1, "locale": "sk", "kind": "worksheet", "title": "Nerovnice",
                "blocks": [{ "kind": "paragraph", "content": [{ "kind": "math", "tex": tex, "mathml": mathml }] }]
            }).to_string());
            let (mut doc, report) = render(&ir).expect("render");
            assert!(report.warnings.is_empty(), "{tex}: {:?}", report.warnings);
            let expected: Vec<(char, Option<f64>)> = expected
                .split(' ')
                .map(|token| {
                    if let Some(glyph) = token.strip_prefix('?') {
                        (glyph.chars().next().unwrap(), None)
                    } else if let Some((space, glyph)) = token.strip_prefix('[').and_then(|t| t.split_once(']')) {
                        (glyph.chars().next().unwrap(), Some(space.parse().unwrap()))
                    } else {
                        (token.chars().next().unwrap(), Some(0.0))
                    }
                })
                .collect();
            let reopened = Document::from_bytes(&doc.to_bytes().expect("DOCX")).expect("reopen DOCX");
            for document in [&doc, &reopened] {
                let glyphs = formula_glyphs(document);
                let text: String = glyphs.iter().map(|g| g.0).collect();
                let wanted: String = expected.iter().map(|e| e.0).collect();
                assert_eq!(text, wanted, "{tex}: glyphs");
                for (index, (glyph, space)) in expected.iter().enumerate().skip(1) {
                    let Some(space) = space else { continue };
                    let (_, left, _, size) = glyphs[index];
                    let previous_right = glyphs[index - 1].2;
                    let actual = (left - previous_right) * 18.0 / size;
                    assert!(
                        (actual - space).abs() < 0.05,
                        "{tex}: {actual:.2} mu before `{glyph}`, KaTeX has {space} mu"
                    );
                }
            }
        }
    }

    /// Word lays out Office Math itself, so the DOCX carries no spacing
    /// characters; a list comma between digits stays its own run so it is not
    /// read as a decimal comma.
    #[test]
    fn word_equations_carry_atoms_without_baked_spacing() {
        let ir = parse(&serde_json::json!({
            "version": 1, "locale": "sk", "kind": "worksheet", "title": "Intervaly",
            "blocks": [{ "kind": "paragraph", "content": [
                { "kind": "math", "tex": "(-3; 2]", "mathml": "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mrow><mo stretchy=\"false\">(</mo><mo>−</mo><mn>3</mn><mo separator=\"true\">;</mo><mn>2</mn><mo stretchy=\"false\">]</mo></mrow></math>" },
                { "kind": "text", "text": " a " },
                { "kind": "math", "tex": "[-1, 1]", "mathml": "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mrow><mo stretchy=\"false\">[</mo><mo>−</mo><mn>1</mn><mo separator=\"true\">,</mo><mn>1</mn><mo stretchy=\"false\">]</mo></mrow></math>" },
                { "kind": "text", "text": " a " },
                { "kind": "math", "tex": "2{,}5", "mathml": "<math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mrow><mn>2,5</mn></mrow></math>" }
            ] }]
        }).to_string());
        let (mut doc, report) = render(&ir).expect("render");
        assert!(report.warnings.is_empty(), "{:?}", report.warnings);
        let reopened = Document::from_bytes(&doc.to_bytes().expect("DOCX")).expect("reopen DOCX");
        let runs: Vec<Vec<String>> = reopened
            .paragraphs()
            .iter()
            .flat_map(|p| p.equations().map(|eq| String::from_utf8(eq.to_xml().expect("OMML")).unwrap()).collect::<Vec<_>>())
            .map(|xml| xml.split("<m:t>").skip(1).map(|t| t.split_once("</m:t>").unwrap().0.to_owned()).collect())
            .collect();
        assert_eq!(runs, [vec!["(−3;2]"], vec!["[−1", ",", "1]"], vec!["2,5"]]);
    }

    /// Every text run of the document: page, left edge, right edge, baseline, text (points).
    fn runs(doc: &Document) -> Vec<(usize, f64, f64, f64, String)> {
        let mut out = Vec::new();
        for (page, frame) in doc.layout().expect("layout").layout.pages.iter().enumerate() {
            oxml_layout::walk(&frame.elements, &mut |element, transform| {
                if let oxml_layout::PositionedElement::Text(run) = element {
                    let x = transform.e + run.origin.x;
                    out.push((page, x, x + run.advances.iter().sum::<f64>(), transform.f + run.origin.y, run.text.clone()));
                }
            });
        }
        out
    }

    fn page_of(doc: &Document, needle: &str) -> usize {
        runs(doc).iter().find(|run| run.4.contains(needle)).unwrap_or_else(|| panic!("{needle} is not printed")).0
    }

    fn page_count(doc: &Document) -> usize {
        doc.layout().expect("layout").layout.pages.len()
    }

    fn document_xml(doc: &mut Document) -> String {
        let bytes = doc.to_bytes().expect("DOCX");
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap();
        let mut xml = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("word/document.xml").unwrap(), &mut xml).unwrap();
        xml
    }

    fn para(text: &str) -> serde_json::Value {
        serde_json::json!({ "kind": "paragraph", "content": [{ "kind": "text", "text": text }] })
    }

    fn cell(text: &str) -> serde_json::Value {
        serde_json::json!({ "blocks": [para(text)] })
    }

    fn sheet(blocks: serde_json::Value) -> PrintDocument {
        parse(&serde_json::json!({ "version": 1, "locale": "cs", "kind": "activity", "title": "T", "blocks": blocks }).to_string())
    }

    #[test]
    fn landscape_is_marked_in_the_word_file() {
        let page = |orientation: &str| {
            let ir = parse(&serde_json::json!({ "version": 1, "locale": "cs", "kind": "activity", "title": "T",
                "page": { "orientation": orientation }, "blocks": [para("text")] }).to_string());
            let (mut doc, _) = render(&ir).expect("render");
            let xml = document_xml(&mut doc);
            let start = xml.find("<w:pgSz").expect("page size");
            xml[start..start + xml[start..].find('>').unwrap()].to_string()
        };
        let landscape = page("landscape");
        assert!(landscape.contains(r#"w:orient="landscape""#) && landscape.contains(r#"w:w="16837""#), "{landscape}");
        assert!(!page("portrait").contains("landscape"));
    }

    #[test]
    fn a_word_bank_prints_on_the_page_of_its_task() {
        let chips = |prefix: &str, height: f64, count: usize| serde_json::json!({
            "kind": "cards", "columns": 4, "heightMm": height,
            "items": (0..count).map(|i| serde_json::json!({ "parts": [{ "blocks": [para(&format!("{prefix}{i}"))] }] })).collect::<Vec<_>>()
        });
        let table = serde_json::json!({ "kind": "table", "headerRows": 1, "rows": [
            [cell("Skupina"), cell("Slova")], [cell("první"), cell("")], [cell("druhá"), cell("KONEC")]
        ] });
        for filler in (170..250).step_by(6) {
            let ir = sheet(serde_json::json!([
                { "kind": "spacer", "heightMm": filler },
                { "kind": "task", "number": 1, "prompt": [{ "kind": "text", "text": "ZADANI" }], "blocks": [chips("slovo", 8.0, 4), table.clone()] },
            ]));
            let (doc, _) = render(&ir).expect("render");
            let pages = ["ZADANI", "slovo0", "slovo3", "Skupina", "KONEC"].map(|text| page_of(&doc, text));
            assert!(pages.iter().all(|page| *page == pages[0]), "{filler} mm: {pages:?}");
        }
        // Tall cards fill pages themselves: they start under their prompt and break between rows.
        let ir = sheet(serde_json::json!([
            { "kind": "spacer", "heightMm": 60 },
            { "kind": "task", "number": 1, "prompt": [{ "kind": "text", "text": "ZADANI" }], "blocks": [chips("karta", 60.0, 16), table] },
        ]));
        let (doc, _) = render(&ir).expect("render");
        assert_eq!((page_of(&doc, "ZADANI"), page_of(&doc, "karta0"), page_of(&doc, "karta15")), (0, 0, 1));
    }

    #[test]
    fn header_rows_stay_with_the_first_body_row() {
        let rows = |body: usize, first: &str| {
            let mut rows = vec![serde_json::json!([cell("HLAVICKA"), cell("B")]), serde_json::json!([cell("PODHLAVICKA"), cell("D")])];
            rows.extend((0..body).map(|i| serde_json::json!([cell(&if i == 0 { format!("PRVNI {first}") } else { format!("r{i}") }), cell("x")])));
            serde_json::json!({ "kind": "table", "headerRows": 2, "rows": rows })
        };
        for filler in 220..262 {
            let (doc, _) = render(&sheet(serde_json::json!([{ "kind": "spacer", "heightMm": filler }, rows(8, "")]))).expect("render");
            let first = page_of(&doc, "PRVNI");
            assert_eq!(page_of(&doc, "HLAVICKA"), first, "{filler} mm");
            assert_eq!(page_of(&doc, "PODHLAVICKA"), first, "{filler} mm");
        }
        // A first row no page can hold still prints, with nothing lost and no empty page before it.
        let long = "dlouhý text ".repeat(900) + "POSLEDNI";
        let (doc, _) = render(&sheet(serde_json::json!([para("uvod"), rows(2, &long)]))).expect("render");
        assert_eq!(page_of(&doc, "HLAVICKA"), page_of(&doc, "uvod"));
        assert!(page_count(&doc) <= 4, "{} pages", page_count(&doc));
        let printed: std::collections::HashSet<usize> = runs(&doc).iter().map(|run| run.0).collect();
        assert_eq!(printed.len(), page_count(&doc), "no empty page");
    }

    #[test]
    fn a_table_that_fills_its_page_adds_no_empty_page() {
        let table = serde_json::json!({ "kind": "table", "rows": [[cell("a"), cell("b")], [cell("KONEC"), cell("c")]] });
        let mut filled_to_the_edge = 0;
        for step in 0..60 {
            let filler = serde_json::json!({ "kind": "spacer", "heightMm": 235.0 + step as f64 * 0.5 });
            let (doc, _) = render(&sheet(serde_json::json!([filler, table]))).expect("render");
            assert_eq!(page_count(&doc), page_of(&doc, "KONEC") + 1, "table last, {filler}");
            let (doc, _) = render(&sheet(serde_json::json!([filler, table, { "kind": "pageBreak" }, para("DALSI")]))).expect("render");
            assert_eq!(page_of(&doc, "DALSI"), page_of(&doc, "KONEC") + 1, "break after the table, {filler}");
            filled_to_the_edge += usize::from(page_of(&doc, "KONEC") == 0);
        }
        assert!((1..60).contains(&filled_to_the_edge), "the sweep passes the foot of the page");
    }

    #[test]
    fn a_blank_never_prints_past_the_end_of_its_line() {
        let blank = |width: u32| serde_json::json!({ "kind": "paragraph", "content": [{ "kind": "blank", "width": width }] });
        let underscores = |block: serde_json::Value| {
            let (doc, _) = render(&sheet(serde_json::json!([block]))).expect("render");
            runs(&doc).into_iter().filter(|run| run.4.contains("___")).collect::<Vec<_>>()
        };
        let mm = |pt: f64| pt * 25.4 / 72.0;
        let right = t::PAGE_W_MM - t::MARGINS_MM[1];
        for (block, limit) in [
            (blank(400), right),
            (serde_json::json!({ "kind": "task", "prompt": [{ "kind": "blank", "width": 400 }], "blocks": [blank(400)] }), right),
            (serde_json::json!({ "kind": "list", "ordered": true, "items": [{ "content": [{ "kind": "blank", "width": 400 }] }] }), right),
            (serde_json::json!({ "kind": "panel", "variant": "tip", "blocks": [blank(400)] }), right - 3.0),
            (serde_json::json!({ "kind": "table", "columns": [1, 1, 1], "rows": [[{ "blocks": [blank(400)] }, cell("a"), cell("b")]] }),
                t::MARGINS_MM[3] + (right - t::MARGINS_MM[3]) / 3.0),
        ] {
            let lines = underscores(block.clone());
            assert!(!lines.is_empty());
            for line in lines {
                assert!(mm(line.2) <= limit + 0.1, "{block}: ends at {:.1} mm, limit {limit:.1}", mm(line.2));
                assert!(mm(line.2) > limit - 8.0, "{block}: the line is still used, ends at {:.1} mm", mm(line.2));
            }
        }
        // One that fits keeps its authored length.
        assert_eq!(underscores(blank(40))[0].4.chars().count(), 40);
    }

    #[test]
    fn merged_rows_keep_the_columns_in_word_and_pdf() {
        let span = |text: &str, rows: u32, cols: u32| serde_json::json!({ "blocks": [para(text)], "rowSpan": rows, "colSpan": cols });
        // A two-row header, as in a record sheet: the second row holds only the middle labels.
        let ir = sheet(serde_json::json!([{ "kind": "table", "headerRows": 2, "columns": [1, 2, 1, 1, 1], "style": "grid", "rows": [
            [span("Kod", 2, 1), span("Cil", 2, 1), { "blocks": [para("Hodnoceni")], "colSpan": 2 }, span("Poznamka", 2, 1)],
            [cell("prvni"), cell("druhe")],
            [cell("A1"), cell("B1"), cell("C1"), cell("D1"), cell("E1")],
            [span("A2", 9, 1), cell("B2"), cell("C2"), cell("D2"), cell("E2")],
            [cell("B3"), cell("C3"), cell("D3"), cell("E3")]
        ] }]));
        let (mut doc, report) = render(&ir).expect("render");
        assert!(report.warnings.is_empty());
        let xml = document_xml(&mut doc);
        assert_eq!(xml.matches(r#"<w:vMerge w:val="restart"/>"#).count(), 4);
        assert_eq!(xml.matches("<w:vMerge/>").count() + xml.matches(r#"<w:vMerge w:val="continue"/>"#).count(), 4);
        let reopened = Document::from_bytes(&doc.to_bytes().unwrap()).expect("reopen");
        for document in [&doc, &reopened] {
            let runs = runs(document);
            let left = |text: &str| runs.iter().find(|run| run.4 == text).unwrap_or_else(|| panic!("{text}")).1;
            for (above, below) in [("Kod", "A1"), ("Cil", "B1"), ("Hodnoceni", "C1"), ("prvni", "C1"), ("druhe", "D1"), ("Poznamka", "E1"),
                ("A1", "A2"), ("B2", "B3"), ("E2", "E3")] {
                assert!((left(above) - left(below)).abs() < 0.6, "{above} {} / {below} {}", left(above), left(below));
            }
        }
    }

    #[test]
    fn cut_cards_in_a_cell_are_one_strip_and_six_fit_a_row() {
        let cards = |columns: u32, count: usize| serde_json::json!({
            "kind": "cards", "columns": columns, "heightMm": 24, "cut": true,
            "items": (0..count).map(|i| serde_json::json!({ "badge": "1", "parts": [{ "blocks": [para(&format!("k{i}."))] }] })).collect::<Vec<_>>()
        });
        let (doc, _) = render(&sheet(serde_json::json!([{ "kind": "table", "style": "plain", "rows": [[{ "blocks": [cards(1, 4)] }, cell("vedle")]] }]))).expect("render");
        let all = runs(&doc);
        let y = |text: &str| all.iter().find(|run| run.4 == text).unwrap().3;
        for (a, b) in [("k0.", "k1."), ("k2.", "k3.")] {
            let step = (y(b) - y(a)) * 25.4 / 72.0;
            assert!((step - 24.0).abs() < 0.6, "cards share their edge, {step:.1} mm apart");
        }
        for columns in [5, 6] {
            let (doc, _) = render(&sheet(serde_json::json!([cards(columns, 12)]))).expect("render");
            let all = runs(&doc);
            let row = |i: usize| all.iter().find(|run| run.4 == format!("k{i}.")).unwrap().3;
            assert_eq!(row(0), row(columns as usize - 1), "{columns} in a row");
            assert!(row(columns as usize) > row(0));
        }
    }

    #[test]
    fn equations_use_cambria_math_and_match_surrounding_text_sizes() {
        let ir = sheet(serde_json::json!([
            {
                "kind": "heading",
                "level": 1,
                "content": [
                    { "kind": "text", "text": "H1 " },
                    { "kind": "math", "tex": "\\frac{a}{b}" }
                ]
            },
            {
                "kind": "heading",
                "level": 2,
                "content": [
                    { "kind": "text", "text": "H2 " },
                    { "kind": "math", "tex": "x^2" }
                ]
            },
            {
                "kind": "paragraph",
                "style": "lead",
                "content": [
                    { "kind": "text", "text": "Lead " },
                    { "kind": "math", "tex": "\\sqrt{n}" }
                ]
            },
            {
                "kind": "paragraph",
                "content": [
                    { "kind": "text", "text": "Body " },
                    { "kind": "math", "tex": "\\frac{1}{2}" }
                ]
            },
            {
                "kind": "table",
                "rows": [[
                    {
                        "blocks": [{
                            "kind": "paragraph",
                            "content": [
                                { "kind": "text", "text": "Cell " },
                                { "kind": "math", "tex": "y_0" }
                            ]
                        }]
                    }
                ]]
            }
        ]));

        let (mut doc, report) = render(&ir).expect("render");
        assert!(report.warnings.is_empty(), "{:?}", report.warnings);

        let bytes = doc.to_bytes().expect("DOCX bytes");
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap();

        let mut settings_xml = String::new();
        std::io::Read::read_to_string(
            &mut archive.by_name("word/settings.xml").expect("word/settings.xml"),
            &mut settings_xml,
        )
        .unwrap();
        assert!(
            settings_xml.contains(r#"<m:mathPr"#)
                && settings_xml.contains(r#"<m:mathFont m:val="Cambria Math"/>"#),
            "settings.xml missing Cambria Math mathPr: {settings_xml}"
        );

        let mut doc_xml = String::new();
        std::io::Read::read_to_string(
            &mut archive.by_name("word/document.xml").expect("word/document.xml"),
            &mut doc_xml,
        )
        .unwrap();

        // Extract every <w:p ...>...</w:p> that contains an <m:oMath
        let expected_sizes: &[(&str, &str)] = &[
            ("H1 ", "40"),   // PT_H1 = 20.0pt -> 40 half-points
            ("H2 ", "27"),   // PT_H2 = 13.5pt -> 27 half-points
            ("Lead ", "23"), // PT_LEAD = 11.5pt -> 23 half-points
            ("Body ", "21"), // PT_BODY = 10.5pt -> 21 half-points
            ("Cell ", "20"), // table cell text = 10.0pt -> 20 half-points
        ];
        for (marker, half_pts) in expected_sizes {
            let marker_pos = doc_xml
                .find(marker)
                .unwrap_or_else(|| panic!("missing marker {marker:?} in document.xml"));
            let p_start = doc_xml[..marker_pos]
                .rfind("<w:p>")
                .or_else(|| doc_xml[..marker_pos].rfind("<w:p "))
                .expect("paragraph start");
            let p_end = marker_pos + doc_xml[marker_pos..].find("</w:p>").expect("paragraph end");
            let p_xml = &doc_xml[p_start..p_end];

            // Paragraph mark <w:pPr><w:rPr> carries matching size
            let ppr_end = p_xml.find("</w:pPr>").expect("w:pPr");
            let ppr = &p_xml[..ppr_end];
            assert!(
                ppr.contains(&format!(r#"<w:sz w:val="{half_pts}"/>"#))
                    && ppr.contains(&format!(r#"<w:szCs w:val="{half_pts}"/>"#)),
                "{marker} paragraph mark missing sz={half_pts}: {ppr}"
            );

            // <m:oMath> runs and <m:ctrlPr> carry Cambria Math + matching size
            let omath_start = p_xml.find("<m:oMath").expect("m:oMath");
            let omath = &p_xml[omath_start..];
            assert!(
                omath.contains(r#"<m:ctrlPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Cambria Math"/>"#),
                "{marker} m:ctrlPr missing Cambria Math: {omath}"
            );
            assert!(
                omath.contains(&format!(r#"<w:sz w:val="{half_pts}"/>"#))
                    && omath.contains(&format!(r#"<w:szCs w:val="{half_pts}"/>"#)),
                "{marker} oMath missing sz={half_pts}: {omath}"
            );
            assert!(
                omath.contains(r#"<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Cambria Math"/>"#)
                    || omath.contains(r#"</m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:cs="Cambria Math"/>"#),
                "{marker} m:r missing w:rPr with Cambria Math: {omath}"
            );
        }

        // Verify PDF layout scales H1 equation larger than body equation
        let reopened = Document::from_bytes(&bytes).expect("reopen");
        let layout = reopened.layout().expect("layout");
        let mut sizes_by_text: Vec<(String, f64)> = Vec::new();
        oxml_layout::walk(&layout.layout.pages[0].elements, &mut |el, _| {
            if let oxml_layout::PositionedElement::Text(run) = el {
                sizes_by_text.push((run.text.clone(), run.font_size));
            }
        });
        let a_size = sizes_by_text
            .iter()
            .find(|(text, _)| text == "a")
            .expect("H1 fraction numerator")
            .1;
        let one_size = sizes_by_text
            .iter()
            .find(|(text, _)| text == "1")
            .expect("Body fraction numerator")
            .1;
        assert!(
            a_size > one_size * 1.6,
            "H1 equation ({a_size}pt) should be much larger than body equation ({one_size}pt)"
        );
    }

    #[test]
    fn option_columns_keep_wrapped_text_clear_of_the_next_column() {
        let ir = parse(r#"{"version":1,"locale":"cs","kind":"worksheet","title":"Gap","blocks":[
          {"kind":"options","columns":2,"items":[
            {"label":"A","content":[{"kind":"text","text":"Soustava má právě jedno řešení, protože přímky jsou různoběžné."}]},
            {"label":"B","content":[{"kind":"text","text":"Grafem řešení jsou dvě rovnoběžné přímky."}]}]}]}"#);
        let (mut doc, _) = render(&ir).unwrap();
        let bytes = doc.to_bytes().unwrap();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap();
        let mut xml = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("word/document.xml").unwrap(), &mut xml).unwrap();
        // 3 mm = 170 twips on the right of the first column only.
        assert_eq!(xml.matches(r#"<w:right w:w="170" w:type="dxa"/>"#).count(), 1, "{xml}");
    }

    #[test]
    fn tick_targets_replace_option_letters_and_print_in_word_and_pdf() {
        let ir = parse(r#"{"version":1,"locale":"cs","kind":"worksheet","title":"Checks","blocks":[
          {"kind":"options","marker":"circle","columns":3,"reveal":true,"items":[
            {"label":"A","content":[{"kind":"text","text":"Ano"}]},
            {"label":"B","content":[{"kind":"text","text":"Ne"}]},
            {"label":"C","content":[{"kind":"text","text":"Nevím"}],"correct":true},
            {"label":"D","content":[{"kind":"text","text":"Nechci odpovídat"}]}]},
          {"kind":"options","marker":"square","items":[
            {"label":"A","content":[{"kind":"text","text":"Matematika"}]}]},
          {"kind":"paragraph","content":[{"kind":"check","shape":"circle"},{"kind":"text","text":" 1  "},{"kind":"check","checked":true}]}]}"#);
        let (mut doc, report) = render(&ir).unwrap();
        assert!(report.warnings.is_empty(), "{:?}", report.warnings);
        let bytes = doc.to_bytes().unwrap();
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&bytes)).unwrap();
        let mut xml = String::new();
        std::io::Read::read_to_string(&mut zip.by_name("word/document.xml").unwrap(), &mut xml).unwrap();
        // Markers replace the letters; four options in three columns take two rows.
        assert!(!xml.contains("A)") && !xml.contains("C)"), "letters printed");
        assert_eq!(xml.matches("\u{25CB}").count(), 4, "three empty circles in the grid and one inline");
        assert_eq!(xml.matches("\u{25C9}").count(), 1, "the revealed answer is marked");
        assert_eq!(xml.matches("\u{2610}").count(), 1);
        assert_eq!(xml.matches("\u{2611}").count(), 1, "checked inline box");
        // Drawn in the embedded symbol face, also when no text needs it.
        assert!(xml.contains(r#"w:ascii="Noto Sans Symbols 2""#));
        assert!(zip.file_names().any(|name| name.starts_with("word/fonts/")), "symbol face embedded");
        let reopened = Document::from_bytes(&bytes).unwrap();
        let tables = reopened.tables();
        assert_eq!(tables[0].row_count(), 2);
        assert_eq!(tables[0].row(0).unwrap().cell_count(), 3);
        // The PDF lays the marks out larger than the option text.
        let layout = reopened.layout().unwrap();
        let mut sizes: Vec<(String, f64)> = Vec::new();
        oxml_layout::walk(&layout.layout.pages[0].elements, &mut |el, _| {
            if let oxml_layout::PositionedElement::Text(run) = el {
                sizes.push((run.text.clone(), run.font_size));
            }
        });
        let size_of = |needle: &str| sizes.iter().find(|(text, _)| text.contains(needle)).map(|(_, size)| *size);
        let mark = size_of("\u{25CB}").expect("circle laid out");
        let text = size_of("Ano").expect("option text laid out");
        assert!(mark > text, "mark {mark}pt vs text {text}pt");
        assert!(reopened.to_pdf().unwrap().starts_with(b"%PDF"));
    }

}
