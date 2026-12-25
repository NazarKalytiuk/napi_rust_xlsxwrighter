// Sparkline module for Excel sparklines
use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::utility::column_name_to_number;
use rust_xlsxwriter::{ChartEmptyCells, Color, Sparkline, SparklineType};

use crate::utils::parse_color;

/// The number of rows and columns of an Excel worksheet.
const MAX_ROWS: u32 = 1_048_576;
const MAX_COLS: u16 = 16_384;

#[napi]
pub struct RuscSparkline {
    sparkline: Sparkline,
    /// Data range given without a sheet name, as (first row, first col, last
    /// row, last col). It refers to the worksheet the sparkline is added to,
    /// whose name is only known at that point.
    local_range: Option<(u32, u16, u32, u16)>,
}

impl Default for RuscSparkline {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscSparkline {
    /// Create a new Sparkline
    #[napi(factory)]
    pub fn new() -> Self {
        RuscSparkline {
            sparkline: Sparkline::new(),
            local_range: None,
        }
    }

    /// Set the data range for the sparkline, e.g. "Sheet1!A1:E1", or "A1:E1"
    /// for a range on the worksheet the sparkline is added to
    #[napi]
    pub fn set_range(&mut self, range: String) -> Result<&Self> {
        let (sheet_name, cell_range) = match range.split('!').collect::<Vec<_>>()[..] {
            [cell_range] => (None, cell_range),
            [sheet_name, cell_range] => (Some(sheet_name), cell_range),
            _ => {
                return Err(Error::new(
                    Status::InvalidArg,
                    "Invalid range format. Use 'Sheet!A1:B10' or 'A1:B10'",
                ));
            }
        };

        // Parse cell range (e.g., "A1:E1")
        let cells: Vec<&str> = cell_range.split(':').collect();
        if cells.len() != 2 {
            return Err(Error::new(
                Status::InvalidArg,
                "Invalid cell range. Use 'A1:E1' format",
            ));
        }

        let (row1, col1) = parse_cell_reference(cells[0])?;
        let (row2, col2) = parse_cell_reference(cells[1])?;

        match sheet_name {
            Some(sheet_name) => {
                self.sparkline = self
                    .sparkline
                    .clone()
                    .set_range((sheet_name, row1, col1, row2, col2));
                self.local_range = None;
            }
            None => self.local_range = Some((row1, col1, row2, col2)),
        }
        Ok(self)
    }

    /// Set the type of sparkline: 'line', 'column', or 'winLose'
    #[napi]
    pub fn set_type(&mut self, sparkline_type: String) -> Result<&Self> {
        let spark_type = match sparkline_type.to_lowercase().as_str() {
            "line" => SparklineType::Line,
            "column" => SparklineType::Column,
            "winlose" | "win_lose" => SparklineType::WinLose,
            _ => {
                return Err(Error::new(
                    Status::InvalidArg,
                    format!(
                        "Invalid sparkline type: {}. Use 'line', 'column', or 'winLose'",
                        sparkline_type
                    ),
                ));
            }
        };
        self.sparkline = self.sparkline.clone().set_type(spark_type);
        Ok(self)
    }

    /// Show markers for the highest point
    #[napi]
    pub fn show_high_point(&mut self, enable: bool) -> &Self {
        self.sparkline = self.sparkline.clone().show_high_point(enable);
        self
    }

    /// Show markers for the lowest point
    #[napi]
    pub fn show_low_point(&mut self, enable: bool) -> &Self {
        self.sparkline = self.sparkline.clone().show_low_point(enable);
        self
    }

    /// Show markers for the first point
    #[napi]
    pub fn show_first_point(&mut self, enable: bool) -> &Self {
        self.sparkline = self.sparkline.clone().show_first_point(enable);
        self
    }

    /// Show markers for the last point
    #[napi]
    pub fn show_last_point(&mut self, enable: bool) -> &Self {
        self.sparkline = self.sparkline.clone().show_last_point(enable);
        self
    }

    /// Show markers for negative points
    #[napi]
    pub fn show_negative_points(&mut self, enable: bool) -> &Self {
        self.sparkline = self.sparkline.clone().show_negative_points(enable);
        self
    }

    /// Show markers for all points
    #[napi]
    pub fn show_markers(&mut self, enable: bool) -> &Self {
        self.sparkline = self.sparkline.clone().show_markers(enable);
        self
    }

    /// Show the horizontal axis
    #[napi]
    pub fn show_axis(&mut self, enable: bool) -> &Self {
        self.sparkline = self.sparkline.clone().show_axis(enable);
        self
    }

    /// Show data from hidden rows/columns
    #[napi]
    pub fn show_hidden_data(&mut self, enable: bool) -> &Self {
        self.sparkline = self.sparkline.clone().show_hidden_data(enable);
        self
    }

    /// Display sparkline right to left
    #[napi]
    pub fn set_right_to_left(&mut self, enable: bool) -> &Self {
        self.sparkline = self.sparkline.clone().set_right_to_left(enable);
        self
    }

    /// Set the color of the sparkline (a `Color`, e.g. "#FF0000" or "red")
    #[napi]
    pub fn set_sparkline_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_sparkline_color(&color)?;
        self.sparkline = self.sparkline.clone().set_sparkline_color(parsed_color);
        Ok(self)
    }

    /// Set the color of the high point marker
    #[napi]
    pub fn set_high_point_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_sparkline_color(&color)?;
        self.sparkline = self.sparkline.clone().set_high_point_color(parsed_color);
        Ok(self)
    }

    /// Set the color of the low point marker
    #[napi]
    pub fn set_low_point_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_sparkline_color(&color)?;
        self.sparkline = self.sparkline.clone().set_low_point_color(parsed_color);
        Ok(self)
    }

    /// Set the color of the first point marker
    #[napi]
    pub fn set_first_point_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_sparkline_color(&color)?;
        self.sparkline = self.sparkline.clone().set_first_point_color(parsed_color);
        Ok(self)
    }

    /// Set the color of the last point marker
    #[napi]
    pub fn set_last_point_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_sparkline_color(&color)?;
        self.sparkline = self.sparkline.clone().set_last_point_color(parsed_color);
        Ok(self)
    }

    /// Set the color of negative point markers
    #[napi]
    pub fn set_negative_points_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_sparkline_color(&color)?;
        self.sparkline = self
            .sparkline
            .clone()
            .set_negative_points_color(parsed_color);
        Ok(self)
    }

    /// Set the color of all point markers
    #[napi]
    pub fn set_markers_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_sparkline_color(&color)?;
        self.sparkline = self.sparkline.clone().set_markers_color(parsed_color);
        Ok(self)
    }

    /// Set the line weight/width
    #[napi]
    pub fn set_line_weight(&mut self, weight: f64) -> &Self {
        self.sparkline = self.sparkline.clone().set_line_weight(weight);
        self
    }

    /// Set the custom maximum value for vertical axis
    #[napi]
    pub fn set_custom_max(&mut self, max: f64) -> &Self {
        self.sparkline = self.sparkline.clone().set_custom_max(max);
        self
    }

    /// Set the custom minimum value for vertical axis
    #[napi]
    pub fn set_custom_min(&mut self, min: f64) -> &Self {
        self.sparkline = self.sparkline.clone().set_custom_min(min);
        self
    }

    /// Set maximum value based on group maximum
    #[napi]
    pub fn set_group_max(&mut self, enable: bool) -> &Self {
        self.sparkline = self.sparkline.clone().set_group_max(enable);
        self
    }

    /// Set minimum value based on group minimum
    #[napi]
    pub fn set_group_min(&mut self, enable: bool) -> &Self {
        self.sparkline = self.sparkline.clone().set_group_min(enable);
        self
    }

    /// Set a predefined style (1-36)
    #[napi]
    pub fn set_style(&mut self, style: u8) -> &Self {
        self.sparkline = self.sparkline.clone().set_style(style);
        self
    }

    /// Set how empty cells are displayed: 'gaps', 'zero', or 'connected'
    #[napi]
    pub fn show_empty_cells_as(&mut self, option: String) -> Result<&Self> {
        let empty_cells = match option.to_lowercase().as_str() {
            "gaps" => ChartEmptyCells::Gaps,
            "zero" => ChartEmptyCells::Zero,
            "connected" => ChartEmptyCells::Connected,
            _ => {
                return Err(Error::new(
                    Status::InvalidArg,
                    format!(
                        "Invalid empty cells option: {}. Use 'gaps', 'zero', or 'connected'",
                        option
                    ),
                ));
            }
        };
        self.sparkline = self.sparkline.clone().show_empty_cells_as(empty_cells);
        Ok(self)
    }

    /// The sparkline as added to the worksheet named `sheet_name`, which a
    /// range set without a sheet name refers to
    pub(crate) fn for_worksheet(&self, sheet_name: &str) -> Sparkline {
        match self.local_range {
            Some((row1, col1, row2, col2)) => self
                .sparkline
                .clone()
                .set_range((sheet_name, row1, col1, row2, col2)),
            None => self.sparkline.clone(),
        }
    }
}

/// Parses a cell reference such as `A1`, `a1` or `$A$1` into a zero-indexed row
/// and column.
fn parse_cell_reference(cell: &str) -> Result<(u32, u16)> {
    let invalid = || {
        Error::new(
            Status::InvalidArg,
            format!("Invalid cell reference: {cell}. Use a cell from A1 to XFD1048576"),
        )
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

/// Parses a `Color` of the JavaScript API. Sparklines report every invalid
/// argument as `InvalidArg`.
fn parse_sparkline_color(color: &str) -> Result<Color> {
    parse_color(color).map_err(|error| Error::new(Status::InvalidArg, error.reason.clone()))
}
