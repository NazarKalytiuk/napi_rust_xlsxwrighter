//! The error bars of chart series. See `chart.rs` for how charts are built up.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{
    ChartErrorBars, ChartErrorBarsDirection, ChartErrorBarsType, ChartFormat, ChartType,
};

use crate::chart_format::{RuscChartFormatLike, to_line_format};
use crate::chart_range::parse_data_range;
use crate::chart_series::Group;
use crate::drawing::{FromName, impl_from_name};
use crate::utils::{finite_number, invalid_arg, non_negative_number};

impl_from_name!([ChartErrorBarsDirection], {
    "both" => Both,
    "minus" => Minus,
    "plus" => Plus,
});

/// Parses a type with its value, or the two ranges of custom error bars.
/// `rust_xlsxwriter` ignores a value outside the limits.
fn parse_error_bars_type(
    error_type: &str,
    value: Option<Either<f64, String>>,
    minus: Option<String>,
) -> Result<ChartErrorBarsType> {
    let parsed = match (error_type, value, minus) {
        ("standardError", None, None) => ChartErrorBarsType::StandardError,
        ("fixedValue", Some(Either::A(value)), None) => {
            const NAME: &str = "The fixed value of chart error bars";
            if finite_number(NAME, value)? <= 0.0 {
                return Err(invalid_arg(format!("{NAME} must be above 0, got {value}")));
            }
            ChartErrorBarsType::FixedValue(value)
        }
        ("percentage", Some(Either::A(value)), None) => ChartErrorBarsType::Percentage(
            non_negative_number("The percentage of chart error bars", value)?,
        ),
        ("standardDeviation", Some(Either::A(value)), None) => {
            ChartErrorBarsType::StandardDeviation(non_negative_number(
                "The standard deviations of chart error bars",
                value,
            )?)
        }
        ("custom", Some(Either::B(plus)), Some(minus)) => ChartErrorBarsType::Custom(
            parse_data_range("plus error bar", &plus)?.range,
            parse_data_range("minus error bar", &minus)?.range,
        ),
        ("standardError", ..) => {
            return Err(invalid_arg(
                "The chart error bars type 'standardError' takes no value",
            ));
        }
        ("fixedValue" | "percentage" | "standardDeviation", ..) => {
            return Err(invalid_arg(format!(
                "The chart error bars type '{error_type}' needs one number"
            )));
        }
        ("custom", ..) => {
            return Err(invalid_arg(
                "The chart error bars type 'custom' needs two ranges, for the plus and the minus values",
            ));
        }
        _ => {
            return Err(invalid_arg(format!(
                "Invalid chart error bars type: {error_type}. Use 'fixedValue', 'percentage', 'standardDeviation', 'standardError' or 'custom'"
            )));
        }
    };
    Ok(parsed)
}

/// Checks that a chart can have the error bars of a series. `rust_xlsxwriter`
/// leaves out those in a direction that the chart doesn't have, and writes the
/// others also where the file format has none.
pub(crate) fn check_error_bars(chart_type: ChartType, has_x: bool, has_y: bool) -> Result<()> {
    if !has_x && !has_y {
        return Ok(());
    }
    let group = Group::of(chart_type);
    let is_horizontal = matches!(
        chart_type,
        ChartType::Bar | ChartType::BarStacked | ChartType::BarPercentStacked
    );
    match group {
        Group::Doughnut | Group::Pie | Group::Radar => Err(invalid_arg(format!(
            "The series of {} charts can't have error bars",
            group.name()
        ))),
        Group::Scatter => Ok(()),
        _ if is_horizontal && has_y => Err(invalid_arg(
            "The series of bar charts have no Y error bars, as their values are on the X axis: use setXErrorBars()",
        )),
        _ if !is_horizontal && has_x => Err(invalid_arg(
            "Only the series of bar and scatter charts can have X error bars: use setYErrorBars()",
        )),
        _ => Ok(()),
    }
}

/// The error bars of a series in one direction.
///
/// A `ChartErrorBars` keeps custom ranges when it gets another type, and saving
/// reads them, so it is only built for a series.
#[napi]
pub struct RuscChartErrorBars {
    error_type: ChartErrorBarsType,
    direction: ChartErrorBarsDirection,
    has_end_cap: bool,
    format: ChartFormat,
}

impl RuscChartErrorBars {
    pub(crate) fn to_error_bars(&self) -> ChartErrorBars {
        let mut error_bars = ChartErrorBars::new();
        error_bars
            .set_type(self.error_type.clone())
            .set_direction(self.direction)
            .set_end_cap(self.has_end_cap)
            .set_format(&mut self.format.clone());
        error_bars
    }
}

impl Default for RuscChartErrorBars {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartErrorBars {
    /// Create error bars with the standard error in both directions
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartErrorBars {
            error_type: ChartErrorBarsType::StandardError,
            direction: ChartErrorBarsDirection::Both,
            has_end_cap: true,
            format: ChartFormat::new(),
        }
    }

    /// Set the type: 'standardError', 'fixedValue', 'percentage' or
    /// 'standardDeviation' with a number, or 'custom' with the ranges of the plus
    /// and the minus values
    #[napi]
    pub fn set_type(
        &mut self,
        error_type: String,
        value: Option<Either<f64, String>>,
        minus: Option<String>,
    ) -> Result<&Self> {
        self.error_type = parse_error_bars_type(&error_type, value, minus)?;
        Ok(self)
    }

    /// Set the direction: 'both', 'minus' or 'plus'
    #[napi]
    pub fn set_direction(&mut self, direction: String) -> Result<&Self> {
        self.direction = ChartErrorBarsDirection::from_name(&direction).ok_or_else(|| {
            invalid_arg(format!(
                "Invalid chart error bars direction: {direction}. Use 'both', 'minus' or 'plus'"
            ))
        })?;
        Ok(self)
    }

    /// Show the caps at the ends of the error bars, or not
    #[napi]
    pub fn set_end_cap(&mut self, enable: bool) -> &Self {
        self.has_end_cap = enable;
        self
    }

    /// Set the line format of the error bars, which keep a copy
    #[napi]
    pub fn set_format(&mut self, format: RuscChartFormatLike) -> Result<&Self> {
        self.format = to_line_format("Error bars", &format)?;
        Ok(self)
    }
}
