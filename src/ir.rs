//! Print-document IR — the JSON schema this crate renders.
//!
//! Field names, enum values and defaults are the public contract. Unknown
//! fields are rejected so producers and this renderer stay in lockstep.

use serde::{Deserialize, Serialize};

/// `locale` / `kind` are part of the contract but the renderer is currently
/// locale-agnostic (labels arrive pre-localised in the IR).
#[allow(dead_code)]
#[derive(Debug, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct PrintDocument {
    pub version: u32,
    pub locale: String,
    pub kind: DocumentKind,
    pub title: String,
    /// Browser presentation retains arbitrary authored HTML/CSS for selectable PDFs.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub presentation: Option<HtmlPresentation>,
    #[serde(default)]
    pub header: Option<Header>,
    #[serde(default)]
    pub footer: Option<Footer>,
    #[serde(default)]
    pub page: Option<Page>,
    #[serde(default)]
    pub theme: Option<Theme>,
    /// Logo printed at the right end of the footer on every page (page
    /// numbers move left of it). Used for brand / free-tier marks.
    #[serde(default)]
    pub watermark: Option<Watermark>,
    pub blocks: Vec<Block>,
}

#[derive(Debug, Deserialize, Serialize)]
#[serde(tag = "kind", rename_all = "camelCase", deny_unknown_fields)]
pub enum HtmlPresentation {
    Html { html: String },
}

#[derive(Debug, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct Watermark {
    pub image: Image,
    /// Printed width; the height follows the image aspect. Default 22 mm.
    #[serde(default, rename = "widthMm")]
    pub width_mm: Option<f64>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "lowercase")]
pub enum DocumentKind {
    Lesson,
    Worksheet,
    Test,
    Activity,
    Print,
}

#[derive(Debug, Default, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct Header {
    #[serde(default)]
    pub left: Option<String>,
    #[serde(default)]
    pub right: Option<String>,
    /// Hairline rule below the header line. Default false; true adds a bottom border.
    #[serde(default)]
    pub rule: Option<bool>,
}

#[derive(Debug, Default, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct Footer {
    #[serde(default)]
    pub left: Option<String>,
    #[serde(default, rename = "pageNumbers")]
    pub page_numbers: Option<bool>,
    #[serde(default, rename = "pageNumberFormat")]
    pub page_number_format: Option<String>,
    /// Hairline rule above the footer line. Default false; true adds a top border.
    #[serde(default)]
    pub rule: Option<bool>,
}

#[derive(Debug, Default, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct Page {
    #[serde(default)]
    pub orientation: Option<Orientation>,
    #[serde(default, rename = "marginsMm")]
    pub margins_mm: Option<[f64; 4]>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "lowercase")]
pub enum Orientation {
    Portrait,
    Landscape,
}

#[derive(Debug, Default, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct Theme {
    #[serde(default)]
    pub accent: Option<String>,
}

// ---------------------------------------------------------------------------
// Inline
// ---------------------------------------------------------------------------

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize, Default)]
#[serde(rename_all = "lowercase")]
pub enum Tone {
    #[default]
    Default,
    Muted,
    Accent,
    Answer,
}

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(tag = "kind", rename_all = "camelCase", deny_unknown_fields)]
pub enum Inline {
    /// Browser markup plus the editable native fallback, shared by all material kinds.
    Html {
        html: String,
        #[serde(default)]
        audience: Option<String>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        marks: Option<HtmlInlineMarks>,
        fallback: Vec<Inline>,
    },
    Text {
        text: String,
        #[serde(default)]
        bold: Option<bool>,
        #[serde(default)]
        italic: Option<bool>,
        #[serde(default)]
        underline: Option<bool>,
        #[serde(default)]
        strike: Option<bool>,
        #[serde(default)]
        code: Option<bool>,
        #[serde(default)]
        sup: Option<bool>,
        #[serde(default)]
        sub: Option<bool>,
        #[serde(default)]
        tone: Option<Tone>,
        /// Syntax token foreground, six hexadecimal digits (optional #).
        #[serde(default)]
        color: Option<String>,
        /// Background behind the text, six hexadecimal digits (optional #):
        /// a highlight in any colour, written as character shading.
        #[serde(default)]
        highlight: Option<String>,
    },
    /// Inline formula. `tex` is the authored LaTeX (kept for text fallbacks
    /// and diagnostics); `mathml` is optional presentation MathML, converted
    /// to OMML when present.
    Math {
        tex: String,
        #[serde(default)]
        mathml: Option<String>,
    },
    Break,
    Blank {
        width: u32,
        #[serde(default)]
        answer: Option<String>,
        #[serde(default)]
        reveal: Option<bool>,
    },
    Link {
        href: String,
        text: String,
    },
    /// Tick target the reader marks by hand on paper: an empty circle (one
    /// answer) or square (any number of answers). `checked` fills it, for
    /// answer keys and examples.
    Check {
        #[serde(default)]
        shape: Option<CheckShape>,
        #[serde(default)]
        checked: Option<bool>,
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize, Default)]
#[serde(rename_all = "lowercase")]
pub enum CheckShape {
    Circle,
    #[default]
    Square,
}

/// What stands in an option's gutter: its letter ("A)") or a tick target.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize, Default)]
#[serde(rename_all = "lowercase")]
pub enum OptionMarker {
    #[default]
    Letter,
    Circle,
    Square,
}

/// Browser context marks; native fallback runs already carry these styles.
#[derive(Debug, Default, Clone, Deserialize, Serialize)]
#[serde(default, deny_unknown_fields)]
pub struct HtmlInlineMarks {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub strike: Option<bool>,
    pub code: Option<bool>,
    pub sup: Option<bool>,
    pub sub: Option<bool>,
    pub tone: Option<Tone>,
    pub color: Option<String>,
}

// ---------------------------------------------------------------------------
// Blocks
// ---------------------------------------------------------------------------

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "lowercase")]
pub enum Align {
    Left,
    Center,
    Right,
    Justify,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize, Default)]
#[serde(rename_all = "lowercase")]
pub enum ParagraphStyle {
    #[default]
    Body,
    Lead,
    Small,
    Caption,
    Label,
    Code,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "lowercase")]
pub enum PanelVariant {
    Note,
    Tip,
    Warning,
    Important,
    Success,
    Story,
    Solution,
    Source,
    Plain,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize, Default)]
#[serde(rename_all = "lowercase")]
pub enum TableStyle {
    Grid,
    #[default]
    Rules,
    Plain,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize, Default)]
#[serde(rename_all = "lowercase")]
pub enum VAlign {
    #[default]
    Top,
    Middle,
    Bottom,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize, Default)]
#[serde(rename_all = "lowercase")]
pub enum RuleTone {
    #[default]
    Muted,
    Accent,
}

/// Picture bytes come either inline (`data`, base64) or from a file the
/// caller controls (`path`) — exactly one of the two. Large exports use
/// `path` so the IR stays small. A page count may send `measure` instead
/// of either: the picture is laid out at those pixel dimensions from a
/// stand-in, so no bytes travel.
///
/// `alt` is accepted for schema parity; DOCX pictures carry no alt text yet.
#[allow(dead_code)]
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct Image {
    #[serde(default)]
    pub data: Option<String>,
    #[serde(default)]
    pub path: Option<std::path::PathBuf>,
    pub mime: String,
    #[serde(default)]
    pub alt: Option<String>,
    #[serde(default)]
    pub caption: Option<String>,
    #[serde(default, rename = "maxWidth")]
    pub max_width: Option<f64>,
    #[serde(default, rename = "maxHeightMm")]
    pub max_height_mm: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub measure: Option<ImageMeasure>,
}

/// Natural size in pixels of a picture represented only by its dimensions.
#[derive(Debug, Clone, Copy, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct ImageMeasure {
    pub width: f64,
    pub height: f64,
}

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct ListItem {
    pub content: Vec<Inline>,
    #[serde(default)]
    pub number: Option<i64>,
    #[serde(default)]
    pub children: Option<Vec<Block>>,
}

#[derive(Debug, Clone, Default, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct TableCell {
    pub blocks: Vec<Block>,
    #[serde(default, rename = "colSpan")]
    pub col_span: Option<u32>,
    /// Rows the cell covers, its own included. As in HTML, the rows below
    /// leave the covered cells out.
    #[serde(default, rename = "rowSpan", skip_serializing_if = "Option::is_none")]
    pub row_span: Option<u32>,
    #[serde(default)]
    pub align: Option<Align>,
    #[serde(default)]
    pub shade: Option<bool>,
    #[serde(default, rename = "vAlign")]
    pub v_align: Option<VAlign>,
}

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct FactRow {
    pub label: String,
    pub blocks: Vec<Block>,
}

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct Field {
    pub label: String,
    #[serde(rename = "widthMm")]
    pub width_mm: f64,
    #[serde(default)]
    pub value: Option<String>,
}

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct OptionItem {
    pub label: String,
    pub content: Vec<Inline>,
    #[serde(default)]
    pub correct: Option<bool>,
    #[serde(default)]
    pub image: Option<Image>,
}

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct CardPart {
    pub blocks: Vec<Block>,
}

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct CardItem {
    pub parts: Vec<CardPart>,
    #[serde(default)]
    pub badge: Option<String>,
}

#[derive(Debug, Clone, Default, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
pub struct GridCell {
    #[serde(default)]
    pub char: Option<String>,
    #[serde(default)]
    pub mark: Option<bool>,
    #[serde(default)]
    pub blocked: Option<bool>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "lowercase")]
pub enum GridAlign {
    Left,
    Center,
}

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(tag = "kind", rename_all = "camelCase", deny_unknown_fields)]
pub enum Block {
    /// Source is retained verbatim. The host browser renders PDFs; native Word
    /// uses the prepared fallback without attempting to interpret browser CSS.
    Html {
        html: String,
        #[serde(default)]
        css: Option<String>,
        #[serde(default)]
        audience: Option<String>,
        #[serde(default)]
        fragment: Option<bool>,
        fallback: Vec<Block>,
    },
    Heading {
        level: u8,
        content: Vec<Inline>,
        #[serde(default)]
        kicker: Option<String>,
        #[serde(default)]
        meta: Option<String>,
        #[serde(default, rename = "pageBreakBefore")]
        page_break_before: Option<bool>,
    },
    Paragraph {
        content: Vec<Inline>,
        #[serde(default)]
        style: Option<ParagraphStyle>,
        #[serde(default)]
        align: Option<Align>,
        #[serde(default)]
        trailing: Option<Vec<Inline>>,
        #[serde(default)]
        indent: Option<u32>,
        #[serde(default, rename = "keepWithNext")]
        keep_with_next: Option<bool>,
    },
    List {
        ordered: bool,
        items: Vec<ListItem>,
        #[serde(default)]
        tight: Option<bool>,
    },
    Table {
        rows: Vec<Vec<TableCell>>,
        #[serde(default)]
        columns: Option<Vec<f64>>,
        #[serde(default, rename = "headerRows")]
        header_rows: Option<u32>,
        #[serde(default)]
        style: Option<TableStyle>,
        #[serde(default)]
        dense: Option<bool>,
    },
    Panel {
        variant: PanelVariant,
        #[serde(default)]
        label: Option<String>,
        blocks: Vec<Block>,
    },
    Image {
        image: Image,
        #[serde(default)]
        align: Option<Align>,
    },
    Gallery {
        images: Vec<Image>,
    },
    Facts {
        rows: Vec<FactRow>,
    },
    Rule {
        #[serde(default)]
        tone: Option<RuleTone>,
    },
    Spacer {
        #[serde(rename = "heightMm")]
        height_mm: f64,
    },
    PageBreak,
    AnswerLines {
        lines: u32,
    },
    AnswerBox {
        #[serde(rename = "heightMm")]
        height_mm: f64,
    },
    Fields {
        items: Vec<Field>,
    },
    Task {
        #[serde(default)]
        number: Option<i64>,
        #[serde(default)]
        points: Option<String>,
        prompt: Vec<Inline>,
        blocks: Vec<Block>,
    },
    Options {
        /// 1–4; more than one lays the options out in a borderless grid.
        #[serde(default)]
        columns: Option<u8>,
        items: Vec<OptionItem>,
        #[serde(default)]
        reveal: Option<bool>,
        #[serde(default)]
        marker: Option<OptionMarker>,
    },
    Cards {
        columns: u8,
        #[serde(default, rename = "heightMm")]
        height_mm: Option<f64>,
        #[serde(default)]
        cut: Option<bool>,
        items: Vec<CardItem>,
    },
    Grid {
        rows: Vec<Vec<Option<GridCell>>>,
        #[serde(default, rename = "rowLabels")]
        row_labels: Option<Vec<String>>,
        #[serde(default, rename = "cellMm")]
        cell_mm: Option<f64>,
        #[serde(default)]
        align: Option<GridAlign>,
    },
}
