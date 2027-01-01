use napi::bindgen_prelude::*;
use rust_xlsxwriter::utility::{cell_range, column_name_to_number};
use rust_xlsxwriter::{
    ChartEmptyCells, ChartType, Color, DataValidationRule, FormatBorder, IgnoreError,
    IntoDataValidationValue, ObjectMovement, XlsxError,
};

/// The number of rows and columns of an Excel worksheet.
pub const MAX_ROWS: u32 = 1_048_576;
pub const MAX_COLS: u16 = 16_384;

/// The size of a worksheet with the default column width and row height, in
/// pixels. Objects such as charts and images have to fit into it:
/// `rust_xlsxwriter` goes through the columns and rows under an object without
/// checking that they exist.
pub const MAX_OBJECT_WIDTH: f64 = MAX_COLS as f64 * 64.0;
pub const MAX_OBJECT_HEIGHT: f64 = MAX_ROWS as f64 * 20.0;

/// The error for an argument that this package rejects itself.
pub fn invalid_arg(message: impl Into<String>) -> Error {
    Error::new(Status::InvalidArg, message.into())
}

/// Converts the result of a fluent `rust_xlsxwriter` call into a JavaScript
/// result, naming the failed action in the error.
pub(crate) trait OrJsError {
    fn or_js_error(self, action: &str) -> Result<()>;
}

impl<T> OrJsError for std::result::Result<T, XlsxError> {
    fn or_js_error(self, action: &str) -> Result<()> {
        self.map(drop).map_err(failed_to(action))
    }
}

/// Makes the JavaScript error for a `rust_xlsxwriter` error, naming the failed
/// action.
pub(crate) fn failed_to(action: &str) -> impl FnOnce(XlsxError) -> Error {
    move |e| Error::new(Status::GenericFailure, format!("Failed to {action}: {e}"))
}

/// Checks that a JavaScript number is a whole number from `min` to `max`, so
/// that a cast to an integer type with that range is lossless. `name` names the
/// value in errors.
pub fn whole_number(name: &str, value: f64, min: f64, max: f64) -> Result<f64> {
    if value.fract() == 0.0 && (min..=max).contains(&value) {
        return Ok(value);
    }
    Err(invalid_arg(format!(
        "{name} must be a whole number from {min} to {max}, got {value}"
    )))
}

/// Checks that a JavaScript number is from `min` to `max`. `name` names the value
/// in errors.
pub fn number_between(name: &str, value: f64, min: f64, max: f64) -> Result<f64> {
    if (min..=max).contains(&value) {
        return Ok(value);
    }
    Err(invalid_arg(format!(
        "{name} must be from {min} to {max}, got {value}"
    )))
}

/// Checks that a JavaScript number is neither infinite nor NaN. `name` names the
/// value in errors.
pub fn finite_number(name: &str, value: f64) -> Result<f64> {
    if value.is_finite() {
        return Ok(value);
    }
    Err(invalid_arg(format!(
        "{name} must be a finite number, got {value}"
    )))
}

/// Checks that a JavaScript number is finite and at least 0. `name` names the
/// value in errors.
pub fn non_negative_number(name: &str, value: f64) -> Result<f64> {
    if finite_number(name, value)? >= 0.0 {
        return Ok(value);
    }
    Err(invalid_arg(format!(
        "{name} must not be negative, got {value}"
    )))
}

/// Checks that a JavaScript number is finite and above 0. `name` names the value
/// in errors.
pub fn positive_number(name: &str, value: f64) -> Result<f64> {
    if finite_number(name, value)? > 0.0 {
        return Ok(value);
    }
    Err(invalid_arg(format!("{name} must be above 0, got {value}")))
}

/// Checks the width of an object on a worksheet in pixels.
pub fn object_width(name: &str, width: f64, min: f64) -> Result<u32> {
    whole_number(name, width, min, MAX_OBJECT_WIDTH).map(|width| width as u32)
}

/// Checks the height of an object on a worksheet in pixels.
pub fn object_height(name: &str, height: f64, min: f64) -> Result<u32> {
    whole_number(name, height, min, MAX_OBJECT_HEIGHT).map(|height| height as u32)
}

/// The part of a formula string that Excel stores, without a leading `=` and
/// array formula braces, which `Formula::new()` removes.
pub fn formula_body(formula: &str) -> &str {
    let formula = formula
        .strip_prefix('{')
        .and_then(|formula| formula.strip_suffix('}'))
        .unwrap_or(formula);
    formula.strip_prefix('=').unwrap_or(formula).trim()
}

/// Checks that a formula isn't empty. `owner` names what it belongs to in
/// errors, e.g. `"a conditional format"`.
pub fn check_formula(owner: &str, formula: String) -> Result<String> {
    if formula_body(&formula).is_empty() {
        return Err(invalid_arg(format!(
            "The formula of {owner} must not be empty"
        )));
    }
    Ok(formula)
}

/// Parses a single-value `ValidationRule` of the JavaScript API, comparing
/// cell input with `value`.
pub fn parse_validation_rule<T: IntoDataValidationValue>(
    rule: &str,
    value: T,
) -> Result<DataValidationRule<T>> {
    match rule {
        "equal" => Ok(DataValidationRule::EqualTo(value)),
        "notEqual" => Ok(DataValidationRule::NotEqualTo(value)),
        "greaterThan" => Ok(DataValidationRule::GreaterThan(value)),
        "lessThan" => Ok(DataValidationRule::LessThan(value)),
        "greaterThanOrEqual" => Ok(DataValidationRule::GreaterThanOrEqualTo(value)),
        "lessThanOrEqual" => Ok(DataValidationRule::LessThanOrEqualTo(value)),
        _ => Err(invalid_arg(format!(
            "Invalid validation rule: {}. Valid values: 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'",
            rule
        ))),
    }
}

/// Parses a `BorderStyle` of the JavaScript API.
pub fn parse_border(border: &str) -> Result<FormatBorder> {
    Ok(match border {
        "none" => FormatBorder::None,
        "thin" => FormatBorder::Thin,
        "medium" => FormatBorder::Medium,
        "thick" => FormatBorder::Thick,
        "double" => FormatBorder::Double,
        "dotted" => FormatBorder::Dotted,
        "dashed" => FormatBorder::Dashed,
        "dashDot" => FormatBorder::DashDot,
        "dashDotDot" => FormatBorder::DashDotDot,
        "slantDashDot" => FormatBorder::SlantDashDot,
        "mediumDashed" => FormatBorder::MediumDashed,
        "mediumDashDot" => FormatBorder::MediumDashDot,
        "mediumDashDotDot" => FormatBorder::MediumDashDotDot,
        "hair" => FormatBorder::Hair,
        _ => {
            return Err(invalid_arg(format!("Invalid border style: {border}")));
        }
    })
}

/// Parses how an image, shape, button or chart moves and sizes with the cells under it.
pub fn parse_object_movement(option: &str) -> Result<ObjectMovement> {
    match option {
        "moveAndSize" => Ok(ObjectMovement::MoveAndSizeWithCells),
        "moveOnly" => Ok(ObjectMovement::MoveButDontSizeWithCells),
        "none" => Ok(ObjectMovement::DontMoveOrSizeWithCells),
        "moveAndSizeAfter" => Ok(ObjectMovement::MoveAndSizeWithCellsAfter),
        _ => Err(invalid_arg(format!(
            "Invalid object movement option: {option}. Use 'moveAndSize', 'moveOnly', 'none', or 'moveAndSizeAfter'"
        ))),
    }
}

/// Checks the length of an alt text. `rust_xlsxwriter` ignores a text over
/// Excel's limit of 255 UTF-16 code units.
pub fn check_alt_text(alt_text: &str) -> Result<()> {
    const MAX_LEN: usize = 255;
    let len = alt_text.encode_utf16().count();
    if len <= MAX_LEN {
        return Ok(());
    }
    Err(invalid_arg(format!(
        "An alt text can have at most {MAX_LEN} characters, got {len}"
    )))
}

/// Parses how a sparkline or chart shows empty cells.
pub fn parse_empty_cells(option: &str) -> Result<ChartEmptyCells> {
    match option.to_lowercase().as_str() {
        "gaps" => Ok(ChartEmptyCells::Gaps),
        "zero" => Ok(ChartEmptyCells::Zero),
        "connected" => Ok(ChartEmptyCells::Connected),
        _ => Err(invalid_arg(format!(
            "Invalid empty cells option: {option}. Use 'gaps', 'zero', or 'connected'"
        ))),
    }
}

/// Parses a `Color` of the JavaScript API: a named color, `#RRGGBB`, or a
/// theme palette color `theme:<color>:<shade>`.
///
/// Excel writes theme colors only where a color is part of a cell style, the
/// worksheet tab, a shape, a chart or a sparkline, so other colors are parsed
/// with [`parse_rgb_color`].
pub fn parse_color(color: &str) -> Result<Color> {
    parse_labeled_color("color", color)
}

/// Parses a color like [`parse_color`], or `default`, which stands for no color
/// of its own.
pub fn parse_color_or_default(color: &str) -> Result<Color> {
    if color.eq_ignore_ascii_case("default") {
        return Ok(Color::Default);
    }
    parse_color(color)
}

/// Parses a named or `#RRGGBB` color for a property that rust_xlsxwriter
/// stores as an RGB value, such as a note background or a conditional format
/// color, where it would silently replace a theme color with a default one.
/// `label` names the color in errors, e.g. `"min color"`.
pub fn parse_rgb_color(label: &str, color: &str) -> Result<Color> {
    match parse_labeled_color(label, color)? {
        Color::Theme(_, _) => Err(invalid_color(
            label,
            color,
            "Theme colors aren't supported here; use a named or #RRGGBB color",
        )),
        rgb => Ok(rgb),
    }
}

fn parse_labeled_color(label: &str, color: &str) -> Result<Color> {
    if let Some(theme) = color.strip_prefix("theme:") {
        return parse_theme_color(theme).ok_or_else(|| {
            invalid_color(
                label,
                color,
                "Theme colors are 'theme:<color>:<shade>' with a color of 0-9 and a shade of 0-5",
            )
        });
    }
    let named = match color.to_lowercase().as_str() {
        "black" => Some(Color::Black),
        "blue" => Some(Color::Blue),
        "brown" => Some(Color::Brown),
        "cyan" => Some(Color::Cyan),
        "gray" => Some(Color::Gray),
        "green" => Some(Color::Green),
        "lime" => Some(Color::Lime),
        "magenta" => Some(Color::Magenta),
        "navy" => Some(Color::Navy),
        "orange" => Some(Color::Orange),
        "pink" => Some(Color::Pink),
        "purple" => Some(Color::Purple),
        "red" => Some(Color::Red),
        "silver" => Some(Color::Silver),
        "white" => Some(Color::White),
        "yellow" => Some(Color::Yellow),
        _ => None,
    };
    named
        .or_else(|| parse_hex_color(color))
        .ok_or_else(|| invalid_arg(format!("Invalid {label}: {color}")))
}

fn invalid_color(label: &str, color: &str, detail: &str) -> Error {
    invalid_arg(format!("Invalid {label}: {color}. {detail}"))
}

/// Parses the `#RRGGBB` form of a color.
fn parse_hex_color(color: &str) -> Option<Color> {
    let hex = color.strip_prefix('#')?;
    if hex.len() != 6 || !hex.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        return None;
    }
    u32::from_str_radix(hex, 16).ok().map(Color::RGB)
}

/// Parses the `<color>:<shade>` part of a `theme:<color>:<shade>` color.
fn parse_theme_color(theme: &str) -> Option<Color> {
    let index = |part: Option<&str>, max: u8| {
        part.filter(|digits| !digits.is_empty() && digits.bytes().all(|byte| byte.is_ascii_digit()))
            .and_then(|digits| digits.parse::<u8>().ok())
            .filter(|value| *value <= max)
    };
    let mut parts = theme.split(':');
    match (index(parts.next(), 9), index(parts.next(), 5), parts.next()) {
        (Some(color), Some(shade), None) => Some(Color::Theme(color, shade)),
        _ => None,
    }
}

/// Helper function to parse chart type strings
pub fn parse_chart_type(chart_type: &str) -> Result<ChartType> {
    match chart_type.to_lowercase().as_str() {
        "area" => Ok(ChartType::Area),
        "areastacked" | "area_stacked" => Ok(ChartType::AreaStacked),
        "areapercentstacked" | "area_percent_stacked" => Ok(ChartType::AreaPercentStacked),
        "bar" => Ok(ChartType::Bar),
        "barstacked" | "bar_stacked" => Ok(ChartType::BarStacked),
        "barpercentstacked" | "bar_percent_stacked" => Ok(ChartType::BarPercentStacked),
        "column" => Ok(ChartType::Column),
        "columnstacked" | "column_stacked" => Ok(ChartType::ColumnStacked),
        "columnpercentstacked" | "column_percent_stacked" => Ok(ChartType::ColumnPercentStacked),
        "doughnut" => Ok(ChartType::Doughnut),
        "line" => Ok(ChartType::Line),
        "linestacked" | "line_stacked" => Ok(ChartType::LineStacked),
        "linepercentstacked" | "line_percent_stacked" => Ok(ChartType::LinePercentStacked),
        "pie" => Ok(ChartType::Pie),
        "radar" => Ok(ChartType::Radar),
        "radarwithmarkers" | "radar_with_markers" => Ok(ChartType::RadarWithMarkers),
        "radarfilled" | "radar_filled" => Ok(ChartType::RadarFilled),
        "scatter" => Ok(ChartType::Scatter),
        "scatterstraight" | "scatter_straight" => Ok(ChartType::ScatterStraight),
        "scatterstraightwithmarkers" | "scatter_straight_with_markers" => {
            Ok(ChartType::ScatterStraightWithMarkers)
        }
        "scattersmooth" | "scatter_smooth" => Ok(ChartType::ScatterSmooth),
        "scattersmoothwithmarkers" | "scatter_smooth_with_markers" => {
            Ok(ChartType::ScatterSmoothWithMarkers)
        }
        "stock" => Ok(ChartType::Stock),
        _ => Err(invalid_arg(format!(
            "Invalid chart type: {}. Valid types: area, bar, column, line, pie, scatter, doughnut, radar, stock",
            chart_type
        ))),
    }
}

/// Parses an `IgnoreErrorType` of the JavaScript API.
pub fn parse_ignore_error(error_type: &str) -> Result<IgnoreError> {
    Ok(match error_type {
        "numberStoredAsText" => IgnoreError::NumberStoredAsText,
        "formulaError" => IgnoreError::FormulaError,
        "formulaDiffers" => IgnoreError::FormulaDiffers,
        "formulaRefersToEmptyCells" => IgnoreError::FormulaRefersToEmptyCells,
        "formulaOmitsCells" => IgnoreError::FormulaOmitsCells,
        "dataValidationError" => IgnoreError::DataValidationError,
        "unlockedCellsWithFormula" => IgnoreError::UnlockedCellsWithFormula,
        "inconsistentColumnFormula" => IgnoreError::InconsistentColumnFormula,
        "twoDigitTextYear" => IgnoreError::TwoDigitTextYear,
        _ => {
            return Err(invalid_arg(format!(
                "Invalid ignore error type: {error_type}"
            )));
        }
    })
}

/// Parses a cell reference such as `A1`, `a1` or `$A$1` into a zero-indexed row
/// and column.
pub fn parse_cell_reference(cell: &str) -> Result<(u32, u16)> {
    let invalid = || {
        invalid_arg(format!(
            "Invalid cell reference: {cell}. Use a cell from A1 to XFD1048576"
        ))
    };

    let reference = cell.strip_prefix('$').unwrap_or(cell);
    let letters = reference
        .bytes()
        .take_while(u8::is_ascii_alphabetic)
        .count();
    let (column, row) = reference.split_at(letters);
    let row = row.strip_prefix('$').unwrap_or(row);
    // Excel's last column, XFD, has three letters. Longer names could exceed
    // the integer type of `column_name_to_number`.
    if !(1..=3).contains(&column.len()) || !row.bytes().all(|byte| byte.is_ascii_digit()) {
        return Err(invalid());
    }

    let column = column_name_to_number(&column.to_ascii_uppercase());
    let row = row
        .parse::<u32>()
        .ok()
        .filter(|row| (1..=MAX_ROWS).contains(row))
        .ok_or_else(invalid)?;
    if column >= MAX_COLS {
        return Err(invalid());
    }
    Ok((row - 1, column))
}

/// Parses a selection of several ranges and cells, such as `B3:D6 I3:K6` or
/// `$B$3:$D$6,$I$3:$K$6`, into the space-separated form that Excel stores.
/// Excel drops a rule with an invalid selection without a message.
pub fn parse_multi_range(ranges: &str) -> Result<String> {
    let areas = ranges
        .split(|separator: char| separator == ',' || separator.is_whitespace())
        .filter(|area| !area.is_empty())
        .map(|area| {
            let (first, last) = area.split_once(':').unwrap_or((area, area));
            let (first_row, first_col) = parse_cell_reference(first)?;
            let (last_row, last_col) = parse_cell_reference(last)?;
            if first_row > last_row || first_col > last_col {
                return Err(invalid_arg(format!(
                        "Invalid range: {area}. Start with the top left cell and end with the bottom right one"
                    )));
            }
            Ok(cell_range(first_row, first_col, last_row, last_col))
        })
        .collect::<Result<Vec<_>>>()?;
    if areas.is_empty() {
        return Err(invalid_arg(
            "A multi range needs at least one range, e.g. 'B3:D6 I3:K6'",
        ));
    }
    Ok(areas.join(" "))
}
