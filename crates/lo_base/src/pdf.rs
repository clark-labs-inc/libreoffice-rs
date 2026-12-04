//! PDF export of a `DatabaseDocument`. Each table is rendered as text rows.

use lo_core::{try_write_text_pdf, units::Length, DatabaseDocument, DbValue, Result};

fn db_value_to_string(value: &DbValue) -> String {
    match value {
        DbValue::Null => String::new(),
        DbValue::Integer(v) => v.to_string(),
        DbValue::Float(v) => v.to_string(),
        DbValue::Bool(v) => v.to_string(),
        DbValue::Text(v) => v.clone(),
    }
}

/// Render the database to PDF bytes.
///
/// # Panics
///
/// Panics if the database contains Unicode text that no installed font can
/// preserve. Prefer [`try_to_pdf`] or [`crate::save_as`] when handling
/// untrusted or arbitrary documents.
pub fn to_pdf(database: &DatabaseDocument) -> Vec<u8> {
    try_to_pdf(database)
        .expect("PDF text contains Unicode that no installed font can preserve")
}

/// Fallible PDF export used by conversion APIs that must reject Unicode text
/// when no installed font can preserve every character.
pub fn try_to_pdf(database: &DatabaseDocument) -> Result<Vec<u8>> {
    let mut lines = Vec::new();
    lines.push(database.meta.title.clone());
    lines.push(String::new());
    for table in &database.tables {
        lines.push(format!("[{}]", table.name));
        let header: Vec<String> = table.columns.iter().map(|c| c.name.clone()).collect();
        lines.push(header.join(" | "));
        for row in &table.rows {
            let cells: Vec<String> = row.iter().map(db_value_to_string).collect();
            lines.push(cells.join(" | "));
        }
        lines.push(String::new());
    }
    try_write_text_pdf(&lines, Length::pt(842.0), Length::pt(595.0))
}
