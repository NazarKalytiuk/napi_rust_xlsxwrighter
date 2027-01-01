//! The cell ranges of charts. They are strings such as `Sheet1!$A$1:$A$5`, which
//! are parsed here: `rust_xlsxwriter` drops a range that it can't parse, or
//! writes it as a text.

use napi::bindgen_prelude::*;
use rust_xlsxwriter::{ChartRange, utility};

use crate::utils::{invalid_arg, parse_cell_reference};

/// A range of cells in a worksheet, with the name of the worksheet unquoted.
struct Area {
    sheet_name: String,
    first: (u32, u16),
    last: (u32, u16),
}

impl Area {
    /// Takes a reference such as `Sheet1!$A$1:$A$5` or `'Sales 2026'!B1` from
    /// the start of `text`, up to a comma or the end. Returns the rest as well.
    /// The error is the reason.
    fn take(text: &str) -> std::result::Result<(Self, &str), String> {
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
        let area = Area {
            sheet_name,
            first: parse_cell(first)?,
            last: parse_cell(last)?,
        };
        if area.first.0 > area.last.0 || area.first.1 > area.last.1 {
            return Err("The first cell must not be after the last one".to_string());
        }
        Ok((area, rest))
    }

    /// Checks that the area is one row or one column. Excel takes larger ones
    /// only for categories with several levels, but `rust_xlsxwriter` 0.107.0
    /// panics for those while saving if the worksheet has no data in a row.
    fn check_line(&self) -> std::result::Result<(), String> {
        if self.first.0 != self.last.0 && self.first.1 != self.last.1 {
            return Err("It must be one row or one column".to_string());
        }
        Ok(())
    }

    fn point_count(&self) -> usize {
        let rows = self.last.0 - self.first.0;
        let cols = u32::from(self.last.1 - self.first.1);
        rows.max(cols) as usize + 1
    }

    fn to_chart_range(&self) -> ChartRange {
        ChartRange::new_from_range(
            &self.sheet_name,
            self.first.0,
            self.first.1,
            self.last.0,
            self.last.1,
        )
    }

    fn to_reference(&self) -> String {
        utility::worksheet_range_absolute(
            &self.sheet_name,
            self.first.0,
            self.first.1,
            self.last.0,
            self.last.1,
        )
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

/// Parses a cell in the form that Excel writes, with the column in upper case. A
/// lower case one would make a name such as `Well done!b2` a reference.
fn parse_cell(cell: &str) -> std::result::Result<(u32, u16), String> {
    if cell.contains(|c: char| c.is_ascii_lowercase()) {
        return Err(format!("The column of {cell} must be in upper case"));
    }
    parse_cell_reference(cell).map_err(|e| e.reason.to_string())
}

/// A parsed range of a chart.
pub(crate) struct DataRange {
    pub(crate) range: ChartRange,
    /// How many points the range has, or `None` if `rust_xlsxwriter` can't tell:
    /// for several areas or a table column.
    pub(crate) point_count: Option<usize>,
}

impl DataRange {
    /// Parses a reference without the leading `=`: one row or column, several of
    /// them in parentheses, or a part of a table such as `Table1[Sales]`. The
    /// error is the reason.
    fn parse(reference: &str) -> std::result::Result<Self, String> {
        if let Some(areas) = reference
            .strip_prefix('(')
            .and_then(|areas| areas.strip_suffix(')'))
        {
            return Self::parse_areas(areas);
        }
        if is_table_reference(reference) {
            return Ok(Self::unparsed(reference));
        }
        match Area::take(reference)? {
            (area, "") => Self::from_area(&area),
            _ => Err("Several areas must be in parentheses".to_string()),
        }
    }

    fn parse_areas(areas: &str) -> std::result::Result<Self, String> {
        let (first, mut rest) = Area::take(areas)?;
        if rest.is_empty() {
            return Self::from_area(&first);
        }
        first.check_line()?;
        let mut references = vec![first.to_reference()];
        while let Some(next) = rest.strip_prefix(',') {
            let (area, after) = Area::take(next)?;
            area.check_line()?;
            references.push(area.to_reference());
            rest = after;
        }
        Ok(Self::unparsed(&format!("({})", references.join(","))))
    }

    fn from_area(area: &Area) -> std::result::Result<Self, String> {
        area.check_line()?;
        Ok(DataRange {
            range: area.to_chart_range(),
            point_count: Some(area.point_count()),
        })
    }

    /// A reference that `rust_xlsxwriter` writes as it is. It knows them by the
    /// leading `=`.
    fn unparsed(reference: &str) -> Self {
        DataRange {
            range: ChartRange::new_from_string(&format!("={reference}")),
            point_count: None,
        }
    }
}

/// Whether a reference has the form of a part of a table: `Table1[Sales]` or
/// `Table1[[#Data],[Sales]]`. A `'` escapes a bracket in a column name.
fn is_table_reference(reference: &str) -> bool {
    let Some((table, columns)) = reference.split_at_checked(reference.find('[').unwrap_or(0))
    else {
        return false;
    };
    if utility::check_name(table).is_err() {
        return false;
    }
    let mut depth = 0;
    let mut chars = columns.chars();
    while let Some(c) = chars.next() {
        match c {
            '\'' => {
                chars.next();
            }
            '[' => depth += 1,
            ']' => depth -= 1,
            _ => {}
        }
        // Only the last bracket closes the first one.
        if depth <= 0 {
            return depth == 0 && columns.len() > 2 && chars.as_str().is_empty();
        }
    }
    false
}

/// Parses the range of `name`, e.g. `"values"`, of a chart series.
pub(crate) fn parse_data_range(name: &str, text: &str) -> Result<DataRange> {
    DataRange::parse(text.strip_prefix('=').unwrap_or(text))
        .map_err(|reason| invalid_arg(format!("Invalid {name} range: {text}. {reason}")))
}

/// The name of a chart element, such as a title, a series or a data label: a
/// text, or a reference to the cell with the text.
///
/// `rust_xlsxwriter` 0.107.0 keeps a text when a reference replaces it, and
/// writes the text. So this keeps track of whether there is one.
#[derive(Clone, Copy, Default)]
pub(crate) struct ElementName {
    has_text: bool,
}

impl ElementName {
    /// Parses a new name, for the `set_name()` of the element. It is a reference
    /// if it starts with `=` or has the form `Sheet1!$A$1`. Fails if a reference
    /// would replace a text. `owner` names the element, e.g. `"a chart title"`.
    pub(crate) fn replace(&mut self, owner: &str, name: &str) -> Result<ChartRange> {
        let Some(range) = parse_name(name).map_err(|reason| {
            invalid_arg(format!(
                "Invalid cell reference for the text of {owner}: {name}. {reason}"
            ))
        })?
        else {
            self.has_text = !name.is_empty();
            return Ok(ChartRange::new_from_string(name));
        };
        if self.has_text {
            return Err(invalid_arg(format!(
                "The cell reference {name} can't replace the text of {owner}: clear the text with an empty string first"
            )));
        }
        Ok(range)
    }

    /// Takes note of a name that was set without [`Self::replace()`], which
    /// `rust_xlsxwriter` takes for a text if it isn't a valid reference.
    pub(crate) fn note(&mut self, name: &str) {
        if !matches!(parse_name(name), Ok(Some(_))) {
            self.has_text = !name.is_empty();
        }
    }
}

/// Parses a name that is a reference, and returns `None` for a text.
fn parse_name(name: &str) -> std::result::Result<Option<ChartRange>, String> {
    match name.strip_prefix('=') {
        Some(reference) => DataRange::parse(reference).map(|parsed| Some(parsed.range)),
        None => match Area::take(name) {
            Ok((area, "")) => DataRange::from_area(&area).map(|parsed| Some(parsed.range)),
            _ => Ok(None),
        },
    }
}
