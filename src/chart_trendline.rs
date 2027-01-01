//! The trendlines of chart series. See `chart.rs` for how charts are built up.
//!
//! `rust_xlsxwriter` writes every setting of a trendline for every type, also
//! those that Excel ignores or can't calculate. So a trendline is checked when a
//! series takes it, and what depends on the chart when a chart takes the series.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{ChartFormat, ChartTrendline, ChartTrendlineType, ChartType};

use crate::chart_format::{RuscChartFont, RuscChartFormatLike, to_chart_format, to_line_format};
use crate::utils::{finite_number, invalid_arg, non_negative_number, whole_number};

/// Parses a type with its value: the order of a polynomial, or the period of a
/// moving average.
fn parse_trendline_type(trend_type: &str, value: Option<f64>) -> Result<ChartTrendlineType> {
    let needs_value = |name| {
        invalid_arg(format!(
            "The trendline type '{trend_type}' needs its {name}"
        ))
    };
    let parsed = match trend_type {
        "none" => ChartTrendlineType::None,
        "exponential" => ChartTrendlineType::Exponential,
        "linear" => ChartTrendlineType::Linear,
        "logarithmic" => ChartTrendlineType::Logarithmic,
        "power" => ChartTrendlineType::Power,
        "polynomial" => {
            let order = value.ok_or_else(|| needs_value("order"))?;
            let order = whole_number("The order of a polynomial trendline", order, 2.0, 6.0)?;
            return Ok(ChartTrendlineType::Polynomial(order as u8));
        }
        "movingAverage" => {
            let period = value.ok_or_else(|| needs_value("period"))?;
            let period = whole_number(
                "The period of a moving average trendline",
                period,
                2.0,
                f64::from(u8::MAX),
            )?;
            return Ok(ChartTrendlineType::MovingAverage(period as u8));
        }
        _ => {
            return Err(invalid_arg(format!(
                "Invalid trendline type: {trend_type}. Use 'none', 'exponential', 'linear', 'logarithmic', 'polynomial', 'power' or 'movingAverage'"
            )));
        }
    };
    if value.is_some() {
        return Err(invalid_arg(format!(
            "The trendline type '{trend_type}' takes no value"
        )));
    }
    Ok(parsed)
}

/// Whether the series of a chart can have trendlines ([MS-OI29500] 2.1.1562).
pub(crate) fn can_have_trendline(chart_type: ChartType) -> bool {
    matches!(
        chart_type,
        ChartType::Area
            | ChartType::Bar
            | ChartType::Column
            | ChartType::Line
            | ChartType::Scatter
            | ChartType::ScatterStraight
            | ChartType::ScatterStraightWithMarkers
            | ChartType::ScatterSmooth
            | ChartType::ScatterSmoothWithMarkers
            | ChartType::Stock
    )
}

/// The trendline of a series.
#[napi]
pub struct RuscChartTrendline {
    trendline: ChartTrendline,
    trend_type: Option<ChartTrendlineType>,
    forward_period: f64,
    backward_period: f64,
    shows_equation: bool,
    shows_r_squared: bool,
    intercept: Option<f64>,
    has_label_format: bool,
    has_label_font: bool,
    pub(crate) deleted_from_legend: bool,
}

impl RuscChartTrendline {
    /// The trendline and its type, if its settings go together.
    pub(crate) fn checked(&self) -> Result<(&ChartTrendline, ChartTrendlineType)> {
        // rust_xlsxwriter would write no trendline.
        let trend_type = self
            .trend_type
            .ok_or_else(|| invalid_arg("A chart trendline needs a type: call setType()"))?;
        match trend_type {
            // Nothing is written.
            ChartTrendlineType::None => return Ok((&self.trendline, trend_type)),
            // [MS-OI29500] 2.1.1453, 2.1.1454
            ChartTrendlineType::MovingAverage(_) if self.shows_equation || self.shows_r_squared => {
                return Err(invalid_arg(
                    "A moving average trendline has no equation or R-squared value to display",
                ));
            }
            ChartTrendlineType::MovingAverage(_)
                if self.forward_period > 0.0 || self.backward_period > 0.0 =>
            {
                return Err(invalid_arg(
                    "A moving average trendline can't have a forward or backward period",
                ));
            }
            _ => {}
        }
        self.check_intercept(trend_type)?;
        let has_label = self.shows_equation || self.shows_r_squared;
        if (self.has_label_format || self.has_label_font) && !has_label {
            return Err(invalid_arg(
                "The label of a trendline can only have a format or font if it shows something: call displayEquation(true) or displayRSquared(true)",
            ));
        }
        Ok((&self.trendline, trend_type))
    }

    /// Checks the intercept, which ECMA-376 part 1, 21.2.2.85 has for three types.
    fn check_intercept(&self, trend_type: ChartTrendlineType) -> Result<()> {
        let Some(intercept) = self.intercept else {
            return Ok(());
        };
        match trend_type {
            ChartTrendlineType::Linear | ChartTrendlineType::Polynomial(_) => Ok(()),
            // y = a * e^(b * x) crosses the axis at a, and has the sign of a.
            ChartTrendlineType::Exponential if intercept > 0.0 => Ok(()),
            ChartTrendlineType::Exponential => Err(invalid_arg(format!(
                "The intercept of an exponential trendline must be above 0, got {intercept}"
            ))),
            _ => Err(invalid_arg(
                "Only exponential, linear and polynomial trendlines can have an intercept",
            )),
        }
    }
}

impl Default for RuscChartTrendline {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartTrendline {
    /// Create a trendline, which needs a type
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartTrendline {
            trendline: ChartTrendline::new(),
            trend_type: None,
            forward_period: 0.0,
            backward_period: 0.0,
            shows_equation: false,
            shows_r_squared: false,
            intercept: None,
            has_label_format: false,
            has_label_font: false,
            deleted_from_legend: false,
        }
    }

    /// Set the type: 'none', 'exponential', 'linear', 'logarithmic', 'power',
    /// 'polynomial' with its order from 2 to 6, or 'movingAverage' with its
    /// period from 2 to 255
    #[napi]
    pub fn set_type(&mut self, trend_type: String, value: Option<f64>) -> Result<&Self> {
        let trend_type = parse_trendline_type(&trend_type, value)?;
        self.trendline.set_type(trend_type);
        self.trend_type = Some(trend_type);
        Ok(self)
    }

    /// Set the line format of the trendline. The trendline keeps a copy.
    #[napi]
    pub fn set_format(&mut self, format: RuscChartFormatLike) -> Result<&Self> {
        self.trendline
            .set_format(&mut to_line_format("Trendlines", &format)?);
        Ok(self)
    }

    /// Set the fill and border of the label with the equation and the R-squared
    /// value. The trendline keeps a copy.
    #[napi]
    pub fn set_label_format(&mut self, format: RuscChartFormatLike) -> Result<&Self> {
        let mut format = to_chart_format(&format)?;
        self.has_label_format = format != ChartFormat::new();
        self.trendline.set_label_format(&mut format);
        Ok(self)
    }

    /// Set the font of the label with the equation and the R-squared value. The
    /// trendline keeps a copy.
    #[napi]
    pub fn set_label_font(&mut self, font: &RuscChartFont) -> &Self {
        self.trendline.set_label_font(&font.font);
        self.has_label_font = true;
        self
    }

    /// Set the name that the legend shows, which is always a text. An empty
    /// string goes back to the one of Excel.
    #[napi]
    pub fn set_name(&mut self, name: String) -> &Self {
        self.trendline.set_name(name);
        self
    }

    /// Set how far the trendline goes on after the data. 0 is off.
    #[napi]
    pub fn set_forward_period(&mut self, period: f64) -> Result<&Self> {
        self.forward_period = non_negative_number("The forward period of a trendline", period)?;
        self.trendline.set_forward_period(period);
        Ok(self)
    }

    /// Set how far the trendline starts before the data. 0 is off.
    #[napi]
    pub fn set_backward_period(&mut self, period: f64) -> Result<&Self> {
        self.backward_period = non_negative_number("The backward period of a trendline", period)?;
        self.trendline.set_backward_period(period);
        Ok(self)
    }

    /// Show the equation of the trendline, or not
    #[napi]
    pub fn display_equation(&mut self, enable: bool) -> &Self {
        self.trendline.display_equation(enable);
        self.shows_equation = enable;
        self
    }

    /// Show the R-squared value of the trendline, or not
    #[napi]
    pub fn display_r_squared(&mut self, enable: bool) -> &Self {
        self.trendline.display_r_squared(enable);
        self.shows_r_squared = enable;
        self
    }

    /// Set the value at which an exponential, linear or polynomial trendline
    /// crosses the Y axis
    #[napi]
    pub fn set_intercept(&mut self, intercept: f64) -> Result<&Self> {
        let intercept = finite_number("The intercept of a trendline", intercept)?;
        self.trendline.set_intercept(intercept);
        self.intercept = Some(intercept);
        Ok(self)
    }

    /// Leave the trendline out of the legend, or show it again
    #[napi]
    pub fn delete_from_legend(&mut self, enable: bool) -> &Self {
        self.trendline.delete_from_legend(enable);
        self.deleted_from_legend = enable;
        self
    }
}
