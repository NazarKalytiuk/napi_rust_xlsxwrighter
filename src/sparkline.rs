// Sparkline module for Excel sparklines
use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{Sparkline, SparklineType};

use crate::drawing::check_line_width;
use crate::sheet_range::{SheetRange, parse_cell};
use crate::utility::{check_sheet_name, range};
use crate::utils::{
    finite_number, invalid_arg, parse_cell_reference, parse_color, parse_empty_cells, whole_number,
};

/// A range as (first row, first col, last row, last col).
type Cells = (u32, u16, u32, u16);

/// Parses a date range, with or without a worksheet name.
fn parse_date_range(text: &str) -> std::result::Result<(Option<String>, Cells), String> {
    if text.contains('!') {
        let range = SheetRange::parse(text)?;
        let cells = (range.first.0, range.first.1, range.last.0, range.last.1);
        return Ok((Some(range.sheet_name), cells));
    }
    let (first, last) = text.split_once(':').unwrap_or((text, text));
    let (first, last) = (parse_cell(first)?, parse_cell(last)?);
    if first.0 > last.0 || first.1 > last.1 {
        return Err("The first cell must not be after the last one".to_string());
    }
    Ok((None, (first.0, first.1, last.0, last.1)))
}

#[napi]
pub struct RuscSparkline {
    sparkline: Sparkline,
    /// Data range given without a sheet name. It refers to the worksheet the
    /// sparkline is added to, whose name is only known at that point.
    local_range: Option<Cells>,
    /// Date range given without a sheet name, like `local_range`.
    local_date_range: Option<Cells>,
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
            local_date_range: None,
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

    /// Set the data range to a range of the worksheet `sheet_name`
    #[napi]
    pub fn set_range_cells(
        &mut self,
        sheet_name: String,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
    ) -> Result<&Self> {
        check_sheet_name(sheet_name.clone())?;
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        self.sparkline = self.sparkline.clone().set_range((
            sheet_name.as_str(),
            first_row,
            first_col,
            last_row,
            last_col,
        ));
        self.local_range = None;
        Ok(self)
    }

    /// Set the range with the dates of the values, one row or one column, in
    /// the forms that the data range has
    #[napi]
    pub fn set_date_range(&mut self, range: String) -> Result<&Self> {
        let (sheet_name, cells) = parse_date_range(&range).map_err(|reason| {
            invalid_arg(format!("Invalid sparkline date range: {range}. {reason}"))
        })?;
        self.replace_date_range(sheet_name, cells)
    }

    /// Set the range with the dates of the values to a range of the worksheet
    /// `sheet_name`, one row or one column
    #[napi]
    pub fn set_date_range_cells(
        &mut self,
        sheet_name: String,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
    ) -> Result<&Self> {
        check_sheet_name(sheet_name.clone())?;
        let cells = range(first_row, first_col, last_row, last_col)?;
        self.replace_date_range(Some(sheet_name), cells)
    }

    /// Let each sparkline of a group show a column of the data range instead of
    /// a row
    #[napi]
    pub fn set_column_order(&mut self, enable: bool) -> &Self {
        self.sparkline = self.sparkline.clone().set_column_order(enable);
        self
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
        let parsed_color = parse_color(&color)?;
        self.sparkline = self.sparkline.clone().set_sparkline_color(parsed_color);
        Ok(self)
    }

    /// Set the color of the high point marker
    #[napi]
    pub fn set_high_point_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_color(&color)?;
        self.sparkline = self.sparkline.clone().set_high_point_color(parsed_color);
        Ok(self)
    }

    /// Set the color of the low point marker
    #[napi]
    pub fn set_low_point_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_color(&color)?;
        self.sparkline = self.sparkline.clone().set_low_point_color(parsed_color);
        Ok(self)
    }

    /// Set the color of the first point marker
    #[napi]
    pub fn set_first_point_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_color(&color)?;
        self.sparkline = self.sparkline.clone().set_first_point_color(parsed_color);
        Ok(self)
    }

    /// Set the color of the last point marker
    #[napi]
    pub fn set_last_point_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_color(&color)?;
        self.sparkline = self.sparkline.clone().set_last_point_color(parsed_color);
        Ok(self)
    }

    /// Set the color of negative point markers
    #[napi]
    pub fn set_negative_points_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_color(&color)?;
        self.sparkline = self
            .sparkline
            .clone()
            .set_negative_points_color(parsed_color);
        Ok(self)
    }

    /// Set the color of all point markers
    #[napi]
    pub fn set_markers_color(&mut self, color: String) -> Result<&Self> {
        let parsed_color = parse_color(&color)?;
        self.sparkline = self.sparkline.clone().set_markers_color(parsed_color);
        Ok(self)
    }

    /// Set the line weight/width
    #[napi]
    pub fn set_line_weight(&mut self, weight: f64) -> Result<&Self> {
        let weight = check_line_width("The line weight of a sparkline", weight)?;
        self.sparkline = self.sparkline.clone().set_line_weight(weight);
        Ok(self)
    }

    /// Set the custom maximum value for vertical axis
    #[napi]
    pub fn set_custom_max(&mut self, max: f64) -> Result<&Self> {
        let max = finite_number("The maximum of a sparkline", max)?;
        self.sparkline = self.sparkline.clone().set_custom_max(max);
        Ok(self)
    }

    /// Set the custom minimum value for vertical axis
    #[napi]
    pub fn set_custom_min(&mut self, min: f64) -> Result<&Self> {
        let min = finite_number("The minimum of a sparkline", min)?;
        self.sparkline = self.sparkline.clone().set_custom_min(min);
        Ok(self)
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
    pub fn set_style(&mut self, style: f64) -> Result<&Self> {
        let style = whole_number("The style of a sparkline", style, 1.0, 36.0)?;
        self.sparkline = self.sparkline.clone().set_style(style as u8);
        Ok(self)
    }

    /// Set how empty cells are displayed: 'gaps', 'zero', or 'connected'
    #[napi]
    pub fn show_empty_cells_as(&mut self, option: String) -> Result<&Self> {
        let empty_cells = parse_empty_cells(&option)?;
        self.sparkline = self.sparkline.clone().show_empty_cells_as(empty_cells);
        Ok(self)
    }

    fn replace_date_range(&mut self, sheet_name: Option<String>, cells: Cells) -> Result<&Self> {
        let (first_row, first_col, last_row, last_col) = cells;
        if first_row != last_row && first_col != last_col {
            return Err(invalid_arg(
                "The date range of a sparkline must be one row or one column",
            ));
        }
        match sheet_name {
            Some(sheet_name) => {
                self.sparkline = self.sparkline.clone().set_date_range((
                    sheet_name.as_str(),
                    first_row,
                    first_col,
                    last_row,
                    last_col,
                ));
                self.local_date_range = None;
            }
            None => self.local_date_range = Some(cells),
        }
        Ok(self)
    }

    /// The sparkline as added to the worksheet named `sheet_name`, which ranges
    /// set without a sheet name refer to
    pub(crate) fn for_worksheet(&self, sheet_name: &str) -> Sparkline {
        let mut sparkline = self.sparkline.clone();
        if let Some((row1, col1, row2, col2)) = self.local_range {
            sparkline = sparkline.set_range((sheet_name, row1, col1, row2, col2));
        }
        if let Some((row1, col1, row2, col2)) = self.local_date_range {
            sparkline = sparkline.set_date_range((sheet_name, row1, col1, row2, col2));
        }
        sparkline
    }
}
