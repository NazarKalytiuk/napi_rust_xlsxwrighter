//! Charts.
//!
//! In `rust_xlsxwriter` the title, legend, axes and areas belong to a `Chart`
//! and are only reachable through it, e.g. `chart.title().set_font(&font)`. So:
//!
//! - `RuscChart` owns the chart and has one flat method per setting of such an
//!   element: `setTitleFont(font)`. Elements of which a chart has several, the
//!   axes, take a selector as the first argument. The methods can be in other
//!   modules, in a `#[napi] impl RuscChart` block of their own, as those of the
//!   axes in `chart_axis.rs` and of the legend in `chart_legend.rs`.
//! - `wrapper.ts` gives them the shape of `rust_xlsxwriter`: `chart.title()`
//!   returns a small object around the same `RuscChart`, whose `setFont()`
//!   calls `setTitleFont()`. There is no native object per element, and so
//!   nothing to share, lock or finalize.
//! - Everything else is a value class with a constructor: the formats, fonts
//!   and layouts in `chart_format.rs`, the series with their markers, points and
//!   data labels in `chart_series.rs`, their trendlines and error bars in
//!   `chart_trendline.rs` and `chart_error_bars.rs`, and the data table in
//!   `chart_legend.rs`. They are copied when they are passed on.
//!
//! What a setting needs is checked as soon as it is known: a value in its
//! setter, a series when a chart of some type takes it, and how the series and
//! the axis settings of a chart go together when the chart is inserted. So are
//! the settings that depend on the other chart of a combined one, for which
//! `chart_combine.rs` keeps what is known about that chart.
//!
//! A chart needs no lock either: inserting it copies it into the worksheet, so
//! only the JavaScript thread uses a `RuscChart`, also during a background save.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{Chart, ChartEmptyCells, ChartType};

use crate::chart_axis::ChartAxes;
use crate::chart_combine::{CombinedChart, has_secondary_series};
use crate::chart_format::{
    RuscChartFont, RuscChartFormatLike, RuscChartLayout, to_chart_format, to_line_format,
};
use crate::chart_legend::{LegendSettings, can_have_data_table};
use crate::chart_range::ElementName;
use crate::chart_series::{Group, RuscChartSeries, SeriesPlacement, check_series_placement};
use crate::utils::{
    MAX_COLS, MAX_ROWS, check_alt_text, finite_number, invalid_arg, parse_chart_type,
    parse_empty_cells, parse_object_movement, whole_number,
};

/// The size of a worksheet with the default column width and row height, in
/// pixels. A chart has to fit into it: `rust_xlsxwriter` goes through the columns
/// and rows under the chart without checking that they exist.
const MAX_WIDTH: f64 = MAX_COLS as f64 * 64.0;
const MAX_HEIGHT: f64 = MAX_ROWS as f64 * 20.0;

/// The width or height of a chart in pixels.
struct Size {
    pixels: f64,
    scale: f64,
}

impl Size {
    /// Checks the scaled size. `name` names it in errors.
    fn check(&self, name: &str, max: f64) -> Result<()> {
        let size = self.pixels * self.scale;
        if (1.0..=max).contains(&size) {
            return Ok(());
        }
        Err(invalid_arg(format!(
            "The scaled {name} of a chart must be from 1 to {max} pixels, got {size}"
        )))
    }
}

/// Chart wrapper for Excel charts
#[napi]
pub struct RuscChart {
    pub(crate) chart: Chart,
    pub(crate) chart_type: ChartType,
    title_name: ElementName,
    pub(crate) axes: ChartAxes,
    /// The placement of each series.
    pub(crate) series: Vec<SeriesPlacement>,
    pub(crate) legend: LegendSettings,
    pub(crate) has_data_table: bool,
    pub(crate) has_high_low_lines: bool,
    pub(crate) combined: Option<CombinedChart>,
    empty_cells: Option<ChartEmptyCells>,
    width: Size,
    height: Size,
}

impl RuscChart {
    /// The chart, for inserting it into a worksheet.
    pub(crate) fn checked(&self) -> Result<&Chart> {
        check_series_placement(self.chart_type, &self.series)?;
        let combined = self.combined.as_ref();
        if let Some(combined) = combined {
            combined.check(self.chart_type, &self.series)?;
        }
        self.axes
            .check(self.chart_type, self.secondary_axes_type())?;
        self.legend.check(self.chart_type, &self.series, combined)?;
        if self.has_data_table
            && combined.is_some_and(|combined| !can_have_data_table(combined.chart_type))
        {
            return Err(invalid_arg(
                "A chart can't have a data table if it is combined with a pie, doughnut, radar or scatter chart",
            ));
        }
        self.check_empty_cells()?;
        self.width.check("width", MAX_WIDTH)?;
        self.height.check("height", MAX_HEIGHT)?;
        Ok(&self.chart)
    }

    /// The type of the chart whose axes the secondary ones are, if a series uses
    /// them. In a combined chart, that is the second one.
    fn secondary_axes_type(&self) -> Option<ChartType> {
        let combined = self.combined.as_ref();
        let is_used = has_secondary_series(&self.series)
            || combined.is_some_and(CombinedChart::has_secondary_series);
        is_used.then(|| combined.map_or(self.chart_type, |combined| combined.chart_type))
    }

    /// Checks that one of the charts can show empty cells as asked for. Excel
    /// uses the default of the type otherwise ([MS-OI29500] 2.1.1452).
    fn check_empty_cells(&self) -> Result<()> {
        let Some(empty_cells) = self.empty_cells else {
            return Ok(());
        };
        let combined = self.combined.as_ref().map(|combined| combined.chart_type);
        let mut chart_types = std::iter::once(self.chart_type).chain(combined);
        if chart_types.any(|chart_type| can_show_empty_cells(chart_type, empty_cells)) {
            return Ok(());
        }
        Err(invalid_arg(match empty_cells {
            ChartEmptyCells::Connected => {
                "Only line charts that aren't stacked, and stock, scatter and radar charts can show empty cells as 'connected'"
            }
            _ => "Stacked area and line charts can only show empty cells as 'zero'",
        }))
    }

    /// Checks that charts of this type can have a setting. `message` says which
    /// ones can.
    pub(crate) fn check_type(
        &self,
        can_have: impl FnOnce(ChartType) -> bool,
        message: &str,
    ) -> Result<()> {
        if can_have(self.chart_type) {
            return Ok(());
        }
        Err(invalid_arg(message))
    }

    fn check_has_up_down_bars(&self) -> Result<()> {
        self.check_type(
            is_line_or_stock,
            "Only line and stock charts can have up-down bars",
        )
    }

    fn check_has_high_low_lines(&self) -> Result<()> {
        self.check_type(
            is_line_or_stock,
            "Only line and stock charts can have high-low lines",
        )
    }

    fn check_has_drop_lines(&self) -> Result<()> {
        self.check_type(
            |chart_type| is_line_or_stock(chart_type) || Group::of(chart_type) == Group::Area,
            "Only area, line and stock charts can have drop lines",
        )
    }
}

fn is_line_or_stock(chart_type: ChartType) -> bool {
    Group::of(chart_type) == Group::Line
}

fn can_show_empty_cells(chart_type: ChartType, empty_cells: ChartEmptyCells) -> bool {
    let is_stacked_line_or_area = matches!(
        chart_type,
        ChartType::AreaStacked
            | ChartType::AreaPercentStacked
            | ChartType::LineStacked
            | ChartType::LinePercentStacked
    );
    match empty_cells {
        ChartEmptyCells::Zero => true,
        ChartEmptyCells::Gaps => !is_stacked_line_or_area,
        ChartEmptyCells::Connected => {
            !is_stacked_line_or_area
                && matches!(
                    Group::of(chart_type),
                    Group::Line | Group::Radar | Group::Scatter
                )
        }
    }
}

/// Checks a factor for the width or height of a chart.
fn check_scale(name: &str, scale: f64) -> Result<f64> {
    if finite_number(name, scale)? > 0.0 {
        return Ok(scale);
    }
    Err(invalid_arg(format!("{name} must be above 0, got {scale}")))
}

#[napi]
impl RuscChart {
    /// Create a new chart with the specified type
    #[napi(constructor)]
    pub fn new(chart_type: String) -> Result<Self> {
        let chart_type = parse_chart_type(&chart_type)?;
        Ok(RuscChart {
            chart: Chart::new(chart_type),
            chart_type,
            title_name: ElementName::default(),
            axes: ChartAxes::default(),
            series: Vec::new(),
            legend: LegendSettings::default(),
            has_data_table: false,
            has_high_low_lines: false,
            combined: None,
            empty_cells: None,
            // The default size of a chart.
            width: Size {
                pixels: 480.0,
                scale: 1.0,
            },
            height: Size {
                pixels: 288.0,
                scale: 1.0,
            },
        })
    }

    /// Add a data series to the chart
    #[napi]
    pub fn add_series(
        &mut self,
        categories: Option<String>,
        values: String,
        name: Option<String>,
    ) -> Result<()> {
        let series = self.chart.add_series();

        if let Some(cat) = categories {
            series.set_categories(&*cat);
        }

        series.set_values(&*values);

        if let Some(n) = name {
            series.set_name(&*n);
        }

        self.series.push(SeriesPlacement::default());
        Ok(())
    }

    /// Add a copy of a series. Fails if it has settings that charts of this type
    /// don't have and that would make the file invalid.
    #[napi]
    pub fn push_series(&mut self, series: &RuscChartSeries) -> Result<()> {
        self.chart.push_series(series.checked(self.chart_type)?);
        self.series.push(series.placement);
        Ok(())
    }

    /// Set the chart title
    #[napi]
    pub fn set_title(&mut self, title: String) -> Result<()> {
        self.title_name.note(&title);
        self.chart.title().set_name(&title);
        Ok(())
    }

    /// Set the X-axis label
    #[napi]
    pub fn set_x_axis_name(&mut self, name: String) -> Result<()> {
        self.axes.x.name.note(&name);
        self.chart.x_axis().set_name(&name);
        Ok(())
    }

    /// Set the Y-axis label
    #[napi]
    pub fn set_y_axis_name(&mut self, name: String) -> Result<()> {
        self.axes.y.name.note(&name);
        self.chart.y_axis().set_name(&name);
        Ok(())
    }

    /// Set the chart style (1-48)
    #[napi]
    pub fn set_style(&mut self, style: u8) -> Result<()> {
        if !(1..=48).contains(&style) {
            return Err(invalid_arg("Chart style must be between 1 and 48"));
        }
        self.chart.set_style(style);
        Ok(())
    }

    /// Check what is otherwise checked when the chart is inserted: that it has
    /// series, and that its settings go together
    #[napi]
    pub fn validate(&mut self) -> Result<()> {
        self.checked()?;
        self.chart
            .validate()
            .map_err(|error| invalid_arg(error.to_string()))?;
        Ok(())
    }
}

/// The object that the chart is on a worksheet, as images and shapes are.
#[napi]
impl RuscChart {
    /// Set the width of the chart in pixels. It is 480 by default.
    #[napi]
    pub fn set_width(&mut self, width: f64) -> Result<()> {
        self.width.pixels = whole_number("The width of a chart", width, 1.0, MAX_WIDTH)?;
        self.chart.set_width(width as u32);
        Ok(())
    }

    /// Set the height of the chart in pixels. It is 288 by default.
    #[napi]
    pub fn set_height(&mut self, height: f64) -> Result<()> {
        self.height.pixels = whole_number("The height of a chart", height, 1.0, MAX_HEIGHT)?;
        self.chart.set_height(height as u32);
        Ok(())
    }

    /// Scale the width of the chart by a factor above 0, e.g. 1.5
    #[napi]
    pub fn set_scale_width(&mut self, scale: f64) -> Result<()> {
        self.width.scale = check_scale("The width scale of a chart", scale)?;
        self.chart.set_scale_width(scale);
        Ok(())
    }

    /// Scale the height of the chart by a factor above 0, e.g. 1.5
    #[napi]
    pub fn set_scale_height(&mut self, scale: f64) -> Result<()> {
        self.height.scale = check_scale("The height scale of a chart", scale)?;
        self.chart.set_scale_height(scale);
        Ok(())
    }

    /// Set the name of the chart. An empty string goes back to "Chart 1" etc.
    #[napi]
    pub fn set_name(&mut self, name: String) {
        self.chart.set_name(name);
    }

    /// Set the alt text of the chart, with at most 255 characters
    #[napi]
    pub fn set_alt_text(&mut self, alt_text: String) -> Result<()> {
        check_alt_text(&alt_text)?;
        self.chart.set_alt_text(alt_text);
        Ok(())
    }

    /// Mark the chart as decorative, so that it needs no alt text, or not
    #[napi]
    pub fn set_decorative(&mut self, enable: bool) {
        self.chart.set_decorative(enable);
    }

    /// Set how the chart moves and sizes with cells: 'moveAndSize', 'moveOnly',
    /// 'none' or 'moveAndSizeAfter'
    #[napi]
    pub fn set_object_movement(&mut self, option: String) -> Result<()> {
        self.chart
            .set_object_movement(parse_object_movement(&option)?);
        Ok(())
    }
}

/// What the chart shows, and the extras of some chart types.
#[napi]
impl RuscChart {
    /// Set the angle of the first slice of a pie or doughnut chart, from 0 to 360
    #[napi]
    pub fn set_rotation(&mut self, rotation: f64) -> Result<()> {
        self.check_type(
            |chart_type| matches!(chart_type, ChartType::Pie | ChartType::Doughnut),
            "Only pie and doughnut charts can have a rotation",
        )?;
        let rotation = whole_number("The rotation of a chart", rotation, 0.0, 360.0)?;
        self.chart.set_rotation(rotation as u16);
        Ok(())
    }

    /// Set the size of the hole of a doughnut chart in percent, from 1 to 90
    #[napi]
    pub fn set_hole_size(&mut self, hole_size: f64) -> Result<()> {
        self.check_type(
            |chart_type| chart_type == ChartType::Doughnut,
            "Only doughnut charts can have a hole size",
        )?;
        // rust_xlsxwriter also takes 0, but Excel doesn't ([MS-OI29500] 2.1.1586).
        let hole_size = whole_number("The hole size of a chart", hole_size, 1.0, 90.0)?;
        self.chart.set_hole_size(hole_size as u8);
        Ok(())
    }

    /// Show bars between the first and last series of a line or stock chart, or
    /// not
    #[napi]
    pub fn set_up_down_bars(&mut self, enable: bool) -> Result<()> {
        self.check_has_up_down_bars()?;
        self.chart.set_up_down_bars(enable);
        Ok(())
    }

    /// Show up-down bars, with a fill and border for those that go up. The chart
    /// keeps a copy.
    #[napi]
    pub fn set_up_bar_format(&mut self, format: RuscChartFormatLike) -> Result<()> {
        self.check_has_up_down_bars()?;
        self.chart.set_up_bar_format(&mut to_chart_format(&format)?);
        Ok(())
    }

    /// Show up-down bars, with a fill and border for those that go down. The
    /// chart keeps a copy.
    #[napi]
    pub fn set_down_bar_format(&mut self, format: RuscChartFormatLike) -> Result<()> {
        self.check_has_up_down_bars()?;
        self.chart
            .set_down_bar_format(&mut to_chart_format(&format)?);
        Ok(())
    }

    /// Show lines between the highest and lowest values of a line or stock chart,
    /// or not
    #[napi]
    pub fn set_high_low_lines(&mut self, enable: bool) -> Result<()> {
        self.check_has_high_low_lines()?;
        self.chart.set_high_low_lines(enable);
        self.has_high_low_lines = enable;
        Ok(())
    }

    /// Show high-low lines with a line format. The chart keeps a copy.
    #[napi]
    pub fn set_high_low_lines_format(&mut self, format: RuscChartFormatLike) -> Result<()> {
        self.check_has_high_low_lines()?;
        self.chart
            .set_high_low_lines_format(&mut to_line_format("High-low lines", &format)?);
        self.has_high_low_lines = true;
        Ok(())
    }

    /// Show lines from the points of an area, line or stock chart to the category
    /// axis, or not
    #[napi]
    pub fn set_drop_lines(&mut self, enable: bool) -> Result<()> {
        self.check_has_drop_lines()?;
        self.chart.set_drop_lines(enable);
        Ok(())
    }

    /// Show drop lines with a line format. The chart keeps a copy.
    #[napi]
    pub fn set_drop_lines_format(&mut self, format: RuscChartFormatLike) -> Result<()> {
        self.check_has_drop_lines()?;
        self.chart
            .set_drop_lines_format(&mut to_line_format("Drop lines", &format)?);
        Ok(())
    }

    /// Set how the chart shows empty cells: as 'gaps', as 'zero' or 'connected'
    #[napi]
    pub fn show_empty_cells_as(&mut self, option: String) -> Result<()> {
        let empty_cells = parse_empty_cells(&option)?;
        self.chart.show_empty_cells_as(empty_cells);
        self.empty_cells = Some(empty_cells);
        Ok(())
    }

    /// Show #N/A errors as empty cells
    #[napi]
    pub fn show_na_as_empty_cell(&mut self) {
        self.chart.show_na_as_empty_cell();
    }

    /// Show the data of hidden rows and columns
    #[napi]
    pub fn show_hidden_data(&mut self) {
        self.chart.show_hidden_data();
    }
}

/// The title, reached through `chart.title()` in JavaScript.
#[napi]
impl RuscChart {
    /// Set the title to a text or the cell of a reference such as
    /// `=Sheet1!$A$1`. An empty string removes it.
    #[napi]
    pub fn set_title_name(&mut self, name: String) -> Result<()> {
        let name = self.title_name.replace("a chart title", &name)?;
        self.chart.title().set_name(&name);
        Ok(())
    }

    /// Hide the title, also the one that Excel adds to a chart with one series
    #[napi]
    pub fn set_title_hidden(&mut self) {
        self.chart.title().set_hidden();
    }

    /// Set the fill and border of the title. The chart keeps a copy.
    #[napi]
    pub fn set_title_format(&mut self, format: RuscChartFormatLike) -> Result<()> {
        let mut format = to_chart_format(&format)?;
        self.chart.title().set_format(&mut format);
        Ok(())
    }

    /// Set the font of the title. The chart keeps a copy.
    #[napi]
    pub fn set_title_font(&mut self, font: &RuscChartFont) {
        self.chart.title().set_font(&font.font);
    }

    /// Set the position of the title, with a layout that has no dimensions. The
    /// chart keeps a copy.
    #[napi]
    pub fn set_title_layout(&mut self, layout: &RuscChartLayout) -> Result<()> {
        let layout = layout.position_only("a chart title")?;
        self.chart.title().set_layout(layout);
        Ok(())
    }

    /// Let the title overlap the plot area, or not
    #[napi]
    pub fn set_title_overlay(&mut self, enable: bool) {
        self.chart.title().set_overlay(enable);
    }
}

/// The chart area and the plot area, reached through `chart.chartArea()` and
/// `chart.plotArea()` in JavaScript.
#[napi]
impl RuscChart {
    /// Set the fill and border of the chart area. The chart keeps a copy.
    #[napi]
    pub fn set_chart_area_format(&mut self, format: RuscChartFormatLike) -> Result<()> {
        let mut format = to_chart_format(&format)?;
        self.chart.chart_area().set_format(&mut format);
        Ok(())
    }

    /// Set the fill and border of the plot area. The chart keeps a copy.
    #[napi]
    pub fn set_plot_area_format(&mut self, format: RuscChartFormatLike) -> Result<()> {
        let mut format = to_chart_format(&format)?;
        self.chart.plot_area().set_format(&mut format);
        Ok(())
    }

    /// Set the position and size of the plot area. The chart keeps a copy.
    #[napi]
    pub fn set_plot_area_layout(&mut self, layout: &RuscChartLayout) {
        self.chart.plot_area().set_layout(&layout.layout);
    }
}
