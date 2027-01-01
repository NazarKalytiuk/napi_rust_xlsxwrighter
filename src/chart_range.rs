//! The cell ranges of charts, which are strings such as `Sheet1!$A$1:$A$5`.

use napi::bindgen_prelude::*;
use rust_xlsxwriter::{ChartRange, utility};

use crate::sheet_range::{SheetRange, parse_cell};
use crate::utils::invalid_arg;

/// Takes a reference from the start of `text`, see [`SheetRange::take()`].
fn take_area(text: &str) -> std::result::Result<(SheetRange, &str), String> {
    SheetRange::take(text, parse_upper_case_cell)
}

/// Parses a cell in the form that Excel writes, with the column in upper case. A
/// lower case one would make a name such as `Well done!b2` a reference.
fn parse_upper_case_cell(cell: &str) -> std::result::Result<(u32, u16), String> {
    if cell.contains(|c: char| c.is_ascii_lowercase()) {
        return Err(format!("The column of {cell} must be in upper case"));
    }
    parse_cell(cell)
}

/// Checks that an area is one row or one column. Excel takes larger ones only for
/// categories with several levels, but `rust_xlsxwriter` 0.109.0 panics for those
/// while saving if the worksheet has no data in a row:
/// <https://github.com/jmcnamara/rust_xlsxwriter/issues/267>.
fn check_line(area: &SheetRange) -> std::result::Result<(), String> {
    if area.first.0 != area.last.0 && area.first.1 != area.last.1 {
        return Err("It must be one row or one column".to_string());
    }
    Ok(())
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
        match take_area(reference)? {
            (area, "") => Self::from_area(&area),
            _ => Err("Several areas must be in parentheses".to_string()),
        }
    }

    fn parse_areas(areas: &str) -> std::result::Result<Self, String> {
        let (first, mut rest) = take_area(areas)?;
        if rest.is_empty() {
            return Self::from_area(&first);
        }
        check_line(&first)?;
        let mut references = vec![first.to_reference()];
        while let Some(next) = rest.strip_prefix(',') {
            let (area, after) = take_area(next)?;
            check_line(&area)?;
            references.push(area.to_reference());
            rest = after;
        }
        Ok(Self::unparsed(&format!("({})", references.join(","))))
    }

    fn from_area(area: &SheetRange) -> std::result::Result<Self, String> {
        check_line(area)?;
        let rows = area.last.0 - area.first.0;
        let cols = u32::from(area.last.1 - area.first.1);
        Ok(DataRange {
            range: ChartRange::new_from_range(
                &area.sheet_name,
                area.first.0,
                area.first.1,
                area.last.0,
                area.last.1,
            ),
            point_count: Some(rows.max(cols) as usize + 1),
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
/// `rust_xlsxwriter` 0.109.0 keeps a text when a reference replaces it, and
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
        None => match take_area(name) {
            Ok((area, "")) => DataRange::from_area(&area).map(|parsed| Some(parsed.range)),
            _ => Ok(None),
        },
    }
}
