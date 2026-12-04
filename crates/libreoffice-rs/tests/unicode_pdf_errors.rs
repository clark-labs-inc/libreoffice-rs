//! Regression coverage for issue #4: converting any office format containing
//! Unicode codepoints uncovered by installed fonts (e.g., private-use Font
//! Awesome icons such as `U+F0E0`) must return `Err(LoError::Unsupported(_))`
//! rather than panicking in `PdfDocument::finish()` or `write_text_pdf()`.

use std::path::PathBuf;
use std::sync::{Mutex, MutexGuard};

use libreoffice_pure::{
    convert_bytes, docx_to_pdf_bytes, pptx_to_pdf_bytes, xlsx_to_pdf_bytes,
};
use lo_core::{CellAddr, CellValue, FormulaDocument, FormulaNode, LoError, Presentation, Workbook};

static FONT_ENV_LOCK: Mutex<()> = Mutex::new(());

struct RestrictedUnicodeFont {
    _guard: MutexGuard<'static, ()>,
    previous: Option<std::ffi::OsString>,
}

impl RestrictedUnicodeFont {
    fn new() -> Self {
        let guard = FONT_ENV_LOCK.lock().unwrap_or_else(|e| e.into_inner());
        let previous = std::env::var_os("LIBREOFFICE_PURE_UNICODE_FONT");
        // Point exclusively at the bundled NotoSansSC regression subset, which
        // deliberately lacks private-use codepoints like U+F0E0 so tests stay
        // deterministic regardless of system fonts.
        let fixture = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("tests/fixtures/NotoSansSC-regression.ttf");
        std::env::set_var("LIBREOFFICE_PURE_UNICODE_FONT", fixture);
        Self {
            _guard: guard,
            previous,
        }
    }
}

impl Drop for RestrictedUnicodeFont {
    fn drop(&mut self) {
        if let Some(previous) = self.previous.take() {
            std::env::set_var("LIBREOFFICE_PURE_UNICODE_FONT", previous);
        } else {
            std::env::remove_var("LIBREOFFICE_PURE_UNICODE_FONT");
        }
    }
}

fn assert_uncovered_pua_error(result: lo_core::Result<Vec<u8>>, label: &str) {
    match result {
        Err(LoError::Unsupported(message)) => {
            assert!(
                message.contains("U+F0E0"),
                "{label}: expected missing codepoint U+F0E0 in error, got: {message}"
            );
        }
        other => panic!("{label}: expected Err(LoError::Unsupported), got: {other:?}"),
    }
}

#[test]
fn pptx_to_pdf_returns_error_on_uncovered_unicode_instead_of_panicking() {
    let _font = RestrictedUnicodeFont::new();

    let mut builder = lo_impress::ImpressBuilder::new("Deck");
    builder.add_title_slide("Contact \u{F0E0}", "Real estate summary");
    let pptx = lo_impress::to_pptx(&builder.presentation).expect("build pptx");

    assert_uncovered_pua_error(pptx_to_pdf_bytes(&pptx), "pptx_to_pdf_bytes");
    assert_uncovered_pua_error(convert_bytes(&pptx, "pptx", "pdf"), "convert_bytes pptx->pdf");
}

#[test]
fn empty_presentation_with_uncovered_title_returns_error_instead_of_panicking() {
    let _font = RestrictedUnicodeFont::new();

    let deck = Presentation::new("Contact \u{F0E0}");
    assert_uncovered_pua_error(
        lo_impress::save_as(&deck, "pdf"),
        "lo_impress::save_as empty deck",
    );
}

#[test]
fn docx_to_pdf_returns_error_on_uncovered_unicode_instead_of_panicking() {
    let _font = RestrictedUnicodeFont::new();

    let doc = lo_writer::from_plain_text("Doc", "Icon glyph: \u{F0E0}");
    let docx = lo_writer::to_docx(&doc).expect("build docx");

    assert_uncovered_pua_error(docx_to_pdf_bytes(&docx), "docx_to_pdf_bytes");
    assert_uncovered_pua_error(convert_bytes(&docx, "docx", "pdf"), "convert_bytes docx->pdf");
}

#[test]
fn xlsx_draw_math_base_pdf_exports_return_error_on_uncovered_unicode() {
    let _font = RestrictedUnicodeFont::new();

    // Calc (XLSX -> PDF)
    let mut wb = Workbook::new("Book");
    wb.sheet_mut(0)
        .unwrap()
        .set(CellAddr::new(0, 0), CellValue::Text("Mail \u{F0E0}".to_string()));
    let xlsx = lo_calc::to_xlsx(&wb).expect("build xlsx");
    assert_uncovered_pua_error(xlsx_to_pdf_bytes(&xlsx), "xlsx_to_pdf_bytes");
    assert_uncovered_pua_error(convert_bytes(&xlsx, "xlsx", "pdf"), "convert_bytes xlsx->pdf");

    // Draw -> PDF
    let mut draw = lo_draw::DrawBuilder::new("Diagram");
    draw.add_text_box("Mail \u{F0E0}", 10.0, 10.0, 50.0, 12.0);
    assert_uncovered_pua_error(lo_draw::save_as(&draw.drawing, "pdf"), "lo_draw::save_as");

    // Math -> PDF
    let formula = FormulaDocument::new("Formula", FormulaNode::Symbol("\u{F0E0}".to_string()));
    assert_uncovered_pua_error(lo_math::save_as(&formula, "pdf"), "lo_math::save_as");

    // Base -> PDF
    let db = lo_base::database_from_csv("DB", "Contacts", "icon\n\u{F0E0}\n").expect("build db");
    assert_uncovered_pua_error(lo_base::save_as(&db, "pdf"), "lo_base::save_as");
}

#[test]
fn markdown_with_uncovered_emoji_succeeds_without_vector_emoji_font() {
    let _font = RestrictedUnicodeFont::new();

    let markdown = "# Commercial Data Map\n\n- ✔ Verified (EN\u{00A0}↔\u{00A0}ES → RL)\n- ⛔ Avoid\n- ⚠️ Warning and 🧩 modern emoji\n";
    let pdf = libreoffice_pure::markdown_to_pdf_bytes("symbols.md", markdown.as_bytes())
        .expect("markdown with uncovered emoji should degrade gracefully instead of failing");
    assert!(pdf.starts_with(b"%PDF-"));
}
