//! References to cells of a named worksheet, such as `Sheet1!$A$1:$D$9`.
//!
//! `rust_xlsxwriter` drops a range that it can't parse or takes it for a text, so
//! the strings are parsed here. The errors of the functions are reasons.

use std::result::Result;

use rust_xlsxwriter::utility;

use crate::utils::parse_cell_reference;

/// A range of cells in a worksheet, with the name of the worksheet unquoted.
#[derive(Clone)]
pub(crate) struct SheetRange {
    pub(crate) sheet_name: String,
    pub(crate) first: (u32, u16),
    pub(crate) last: (u32, u16),
}

impl SheetRange {
    /// Takes a reference such as `Sheet1!$A$1:$A$5` or `'Sales 2026'!B1` from
    /// the start of `text`, up to a comma or the end. Returns the rest as well.
    /// `parse_cell` parses one cell.
    pub(crate) fn take(
        text: &str,
        parse_cell: fn(&str) -> Result<(u32, u16), String>,
    ) -> Result<(Self, &str), String> {
        const NO_SHEET_NAME: &str = "It needs a worksheet name, as in Sheet1!$A$1:$A$5";

        let (sheet_name, rest) = match text.strip_prefix('\'') {
            Some(quoted) => take_quoted(quoted)
                .and_then(|(name, rest)| Some((name, rest.strip_prefix('!')?)))
                .ok_or("The quotes around the worksheet name are incomplete")?,
            None => text
                .split_once('!')
                .map(|(name, rest)| (name.to_string(), rest))
                .ok_or(NO_SHEET_NAME)?,
        };
        if sheet_name.is_empty() {
            return Err(NO_SHEET_NAME.to_string());
        }
        utility::check_sheet_name(&sheet_name).map_err(|e| e.to_string())?;

        let (cells, rest) = rest.split_at(rest.find(',').unwrap_or(rest.len()));
        let (first, last) = cells.split_once(':').unwrap_or((cells, cells));
        let range = SheetRange {
            sheet_name,
            first: parse_cell(first)?,
            last: parse_cell(last)?,
        };
        if range.first.0 > range.last.0 || range.first.1 > range.last.1 {
            return Err("The first cell must not be after the last one".to_string());
        }
        Ok((range, rest))
    }

    /// Parses a text that is one reference, with or without a leading `=` and
    /// with columns in upper or lower case.
    pub(crate) fn parse(text: &str) -> Result<Self, String> {
        match Self::take(text.strip_prefix('=').unwrap_or(text), parse_cell)? {
            (range, "") => Ok(range),
            _ => Err("It must be one range".to_string()),
        }
    }

    pub(crate) fn to_reference(&self) -> String {
        utility::worksheet_range_absolute(
            &self.sheet_name,
            self.first.0,
            self.first.1,
            self.last.0,
            self.last.1,
        )
    }
}

/// Parses a cell such as `A1`, `a1` or `$A$1`.
pub(crate) fn parse_cell(cell: &str) -> Result<(u32, u16), String> {
    parse_cell_reference(cell).map_err(|e| e.reason.to_string())
}

/// Parses a link to one cell, such as `=Sheet1!$A$1`, `=$A$1` or the name of a
/// defined name, into the form that Excel stores: absolute and without the `=`.
pub(crate) fn parse_cell_link(text: &str) -> Result<String, String> {
    let link = text.strip_prefix('=').unwrap_or(text);
    if link.contains('!') {
        let range = SheetRange::parse(link)?;
        return if range.first == range.last {
            Ok(range.to_reference())
        } else {
            Err("It must be one cell".to_string())
        };
    }
    match parse_cell_reference(link) {
        Ok((row, col)) => Ok(utility::row_col_to_cell_absolute(row, col)),
        Err(_) if utility::check_name(link).is_ok() => Ok(link.to_string()),
        Err(error) => Err(error.reason.to_string()),
    }
}

/// Takes a quoted name, without its first quote, from the start of `text`. A
/// quote inside of the name is doubled.
fn take_quoted(text: &str) -> Option<(String, &str)> {
    let mut name = String::new();
    let mut rest = text;
    loop {
        let (part, after) = rest.split_once('\'')?;
        name.push_str(part);
        match after.strip_prefix('\'') {
            Some(after) => {
                name.push('\'');
                rest = after;
            }
            None => return Some((name, after)),
        }
    }
}
