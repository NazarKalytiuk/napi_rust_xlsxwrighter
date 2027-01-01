//! Charts.
//!
//! In `rust_xlsxwriter` the title, legend, axes and areas belong to a `Chart`
//! and are only reachable through it, e.g. `chart.title().set_font(&font)`. So:
//!
//! - `RuscChart` owns the chart and has one flat method per setting of such an
//!   element: `setTitleFont(font)`. Elements of which a chart has several, the
//!   axes, take a selector as the first argument. The methods can be in other
//!   modules, in a `#[napi] impl RuscChart` block of their own.
//! - `wrapper.ts` gives them the shape of `rust_xlsxwriter`: `chart.title()`
//!   returns a small object around the same `RuscChart`, whose `setFont()`
//!   calls `setTitleFont()`. There is no native object per element, and so
//!   nothing to share, lock or finalize.
//! - Everything else is a value class with a constructor: the formats, fonts
//!   and layouts in `chart_format.rs`. They are copied when they are passed on.
//!
//! A chart needs no lock either: inserting it copies it into the worksheet, so
//! only the JavaScript thread uses a `RuscChart`, also during a background save.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{Chart, ChartTitle};

use crate::chart_format::{RuscChartFont, RuscChartFormatLike, RuscChartLayout, to_chart_format};
use crate::utils::{invalid_arg, parse_chart_type};

/// Chart wrapper for Excel charts
#[napi]
pub struct RuscChart {
    pub(crate) chart: Chart,
}

#[napi]
impl RuscChart {
    /// Create a new chart with the specified type
    #[napi(constructor)]
    pub fn new(chart_type: String) -> Result<Self> {
        let chart_type_enum = parse_chart_type(&chart_type)?;
        Ok(RuscChart {
            chart: Chart::new(chart_type_enum),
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

        Ok(())
    }

    /// Set the chart title
    #[napi]
    pub fn set_title(&mut self, title: String) -> Result<()> {
        self.chart.title().set_name(&title);
        Ok(())
    }

    /// Set the X-axis label
    #[napi]
    pub fn set_x_axis_name(&mut self, name: String) -> Result<()> {
        self.chart.x_axis().set_name(&name);
        Ok(())
    }

    /// Set the Y-axis label
    #[napi]
    pub fn set_y_axis_name(&mut self, name: String) -> Result<()> {
        self.chart.y_axis().set_name(&name);
        Ok(())
    }

    /// Set the chart style (1-48)
    #[napi]
    pub fn set_style(&mut self, style: u8) -> Result<()> {
        if !(1..=48).contains(&style) {
            return Err(Error::new(
                Status::InvalidArg,
                "Chart style must be between 1 and 48".to_string(),
            ));
        }
        self.chart.set_style(style);
        Ok(())
    }

    /// Hide the chart legend
    #[napi]
    pub fn set_legend_hidden(&mut self) -> Result<()> {
        self.chart.legend().set_hidden();
        Ok(())
    }
}

/// The title, reached through `chart.title()` in JavaScript.
#[napi]
impl RuscChart {
    /// Set the title to a text or the cell of a reference such as
    /// `=Sheet1!$A$1`. An empty string removes it.
    #[napi]
    pub fn set_title_name(&mut self, name: String) -> Result<()> {
        set_title_name(self.chart.title(), &name)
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

/// Sets the name of a title. Fails if a cell reference would replace a text:
/// `rust_xlsxwriter` 0.107.0 keeps the text then, and writes that.
fn set_title_name(title: &mut ChartTitle, name: &str) -> Result<()> {
    let mut replaced = title.clone();
    replaced.set_name("").set_name(name);
    let mut updated = title.clone();
    updated.set_name(name);
    if updated != replaced {
        return Err(invalid_arg(format!(
            "The cell reference {name} can't replace the text of a chart title: clear the text with an empty string first"
        )));
    }
    *title = updated;
    Ok(())
}
