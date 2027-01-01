//! The axes of charts: the axis settings of `RuscChart`. See `chart.rs` for how
//! charts are built up.
//!
//! What an axis can have depends on its kind. The type of the chart makes it a
//! value or a category axis, and a category axis can be a date axis as well.
//! `rust_xlsxwriter` leaves out some settings that an axis can't have, and writes
//! others where the file format doesn't allow them. So a setting is checked in
//! its setter if the type of the chart tells, and otherwise when the chart is
//! inserted.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{
    ChartAxis, ChartAxisCrossing, ChartAxisDateUnitType, ChartAxisDisplayUnitType,
    ChartAxisLabelAlignment, ChartAxisLabelPosition, ChartAxisTickType, ChartType, ExcelDateTime,
};

use crate::chart::RuscChart;
use crate::chart_format::{
    RuscChartFont, RuscChartFormatLike, RuscChartLayout, RuscChartLine, to_chart_format,
};
use crate::chart_range::ElementName;
use crate::chart_series::Group;
use crate::datetime::{datetime_from_js, from_js_date};
use crate::drawing::{FromName, impl_from_name};
use crate::utils::{finite_number, invalid_arg, whole_number};

impl_from_name!([ChartAxisDateUnitType], {
    "days" => Days,
    "months" => Months,
    "years" => Years,
});

impl_from_name!([ChartAxisDisplayUnitType], {
    "none" => None,
    "hundreds" => Hundreds,
    "thousands" => Thousands,
    "tenThousands" => TenThousands,
    "hundredThousands" => HundredThousands,
    "millions" => Millions,
    "tenMillions" => TenMillions,
    "hundredMillions" => HundredMillions,
    "billions" => Billions,
    "trillions" => Trillions,
});

impl_from_name!([ChartAxisLabelAlignment], {
    "center" => Center,
    "left" => Left,
    "right" => Right,
});

impl_from_name!([ChartAxisLabelPosition], {
    "nextTo" => NextTo,
    "high" => High,
    "low" => Low,
    "none" => None,
});

impl_from_name!([ChartAxisTickType], {
    "none" => None,
    "inside" => Inside,
    "outside" => Outside,
    "cross" => Cross,
});

/// Which axis of a chart: the first argument of the axis methods.
#[derive(Clone, Copy)]
enum AxisId {
    X,
    Y,
    X2,
    Y2,
}

impl_from_name!([AxisId], {
    "x" => X,
    "y" => Y,
    "x2" => X2,
    "y2" => Y2,
});

impl AxisId {
    /// The name of the axis in errors.
    fn name(self) -> &'static str {
        match self {
            Self::X => "X axis",
            Self::Y => "Y axis",
            Self::X2 => "secondary X axis",
            Self::Y2 => "secondary Y axis",
        }
    }

    /// The axis in the same direction for the series on the primary axes.
    fn primary(self) -> Self {
        match self {
            Self::X | Self::X2 => Self::X,
            Self::Y | Self::Y2 => Self::Y,
        }
    }
}

/// What the type of a chart makes an axis.
#[derive(Clone, Copy, PartialEq, Eq)]
enum AxisKind {
    /// Evenly spaced categories, or dates
    Category,
    /// Numbers
    Value,
}

impl AxisKind {
    /// The kind of an axis, or `None` if charts of this type have no axes.
    fn of(chart_type: ChartType, id: AxisId) -> Option<Self> {
        let is_x = matches!(id.primary(), AxisId::X);
        let has_categories = match Group::of(chart_type) {
            Group::Pie | Group::Doughnut => return None,
            Group::Scatter => false,
            // Bar charts are column charts on their side.
            _ if is_horizontal_bar(chart_type) => !is_x,
            _ => is_x,
        };
        Some(if has_categories {
            Self::Category
        } else {
            Self::Value
        })
    }
}

fn is_horizontal_bar(chart_type: ChartType) -> bool {
    matches!(
        chart_type,
        ChartType::Bar | ChartType::BarStacked | ChartType::BarPercentStacked
    )
}

/// The settings of an axis that are checked together with others.
#[derive(Default)]
pub(crate) struct AxisSettings {
    pub(crate) name: ElementName,
    /// Whether a category axis was made a date axis or a text axis.
    is_date: Option<bool>,
    min: Option<f64>,
    max: Option<f64>,
    has_log_base: bool,
    major_unit: Option<f64>,
    minor_unit: Option<f64>,
    has_date_unit_type: bool,
    has_display_units: bool,
    has_label_alignment: bool,
    has_label_interval: bool,
    has_tick_interval: bool,
    has_tick_position: bool,
    crossing: Option<ChartAxisCrossing>,
}

impl AxisSettings {
    /// Whether a category axis with these settings is a date axis, which it is by
    /// default in stock charts.
    fn is_date(&self, chart_type: ChartType) -> bool {
        self.is_date.unwrap_or(chart_type == ChartType::Stock)
    }

    /// Checks the minimum and maximum against each other and the scale.
    fn check_bounds(&self, axis: &str) -> Result<()> {
        if let (Some(min), Some(max)) = (self.min, self.max)
            && min >= max
        {
            return Err(invalid_arg(format!(
                "The minimum of the {axis} must be less than the maximum, got {min} and {max}"
            )));
        }
        for (name, bound) in [("minimum", self.min), ("maximum", self.max)] {
            if let Some(bound) = bound
                && self.has_log_base
                && bound <= 0.0
            {
                return Err(invalid_arg(format!(
                    "The {name} of the {axis} must be above 0 for a logarithmic scale, got {bound}"
                )));
            }
        }
        Ok(())
    }

    /// Checks the settings that only a date axis can have, for an axis that isn't
    /// one.
    fn check_no_date_settings(&self, axis: &str) -> Result<()> {
        for (is_set, setting) in [
            (self.min.is_some(), "a minimum"),
            (self.max.is_some(), "a maximum"),
            (self.major_unit.is_some(), "a major unit"),
            (self.minor_unit.is_some(), "a minor unit"),
            (self.has_date_unit_type, "a date unit type"),
        ] {
            if is_set {
                return Err(invalid_arg(format!(
                    "The {axis} can only have {setting} as a date axis: call setDateAxis(true)"
                )));
            }
        }
        Ok(())
    }

    /// Checks the settings that only a text axis can have, for a date axis.
    fn check_no_text_settings(&self, axis: &str) -> Result<()> {
        for (is_set, setting) in [
            (self.has_label_alignment, "a label alignment"),
            (self.has_label_interval, "a label interval"),
            (self.has_tick_interval, "a tick interval"),
        ] {
            if is_set {
                return Err(invalid_arg(format!(
                    "The {axis} can't have {setting} because it is a date axis"
                )));
            }
        }
        Ok(())
    }

    /// Checks the settings that only one kind of axis can have, for a secondary
    /// axis that is a category axis in one of two combined charts and a value axis
    /// in the other one.
    fn check_no_kind_settings(&self, axis: &str) -> Result<()> {
        let has_crossing_value = matches!(
            self.crossing,
            Some(ChartAxisCrossing::CategoryNumber(_) | ChartAxisCrossing::AxisValue(_))
        );
        for (is_set, setting) in [
            (self.is_date.is_some(), "a date or text type"),
            (self.min.is_some(), "a minimum"),
            (self.max.is_some(), "a maximum"),
            (self.has_log_base, "a logarithmic scale"),
            (self.major_unit.is_some(), "a major unit"),
            (self.minor_unit.is_some(), "a minor unit"),
            (self.has_date_unit_type, "a date unit type"),
            (self.has_display_units, "display units"),
            (self.has_label_alignment, "a label alignment"),
            (self.has_label_interval, "a label interval"),
            (self.has_tick_interval, "a tick interval"),
            (
                self.has_tick_position,
                "a position relative to the tick marks",
            ),
            (has_crossing_value, "a crossing at a category or value"),
        ] {
            if is_set {
                return Err(invalid_arg(format!(
                    "The {axis} can't have {setting}: it has categories in one of the combined charts and values in the other one"
                )));
            }
        }
        Ok(())
    }

    /// Checks the values of a date axis. Excel takes units of at least 1 there
    /// ([MS-OI29500] 2.1.1493 and 2.1.1499).
    fn check_dates(&self, axis: &str) -> Result<()> {
        for (name, unit) in [("major", self.major_unit), ("minor", self.minor_unit)] {
            if let Some(unit) = unit
                && unit < 1.0
            {
                return Err(invalid_arg(format!(
                    "The {name} unit of the {axis} must be at least 1 for a date axis, got {unit}"
                )));
            }
        }
        for (name, date) in [("minimum", self.min), ("maximum", self.max)] {
            if let Some(date) = date
                && let Err(error) = ExcelDateTime::from_serial_datetime(date)
            {
                return Err(invalid_arg(format!(
                    "The {name} of the {axis} isn't a date: {error}"
                )));
            }
        }
        Ok(())
    }

    /// Checks where the other axis crosses a category axis.
    fn check_category_crossing(&self, axis: &str, is_date: bool) -> Result<()> {
        match self.crossing {
            Some(ChartAxisCrossing::CategoryNumber(_)) if is_date => Err(invalid_arg(format!(
                "The crossing of the {axis} can't be a category number because it is a date axis: use 'axisValue' with a date"
            ))),
            Some(ChartAxisCrossing::AxisValue(_)) if !is_date => Err(invalid_arg(format!(
                "The crossing of the {axis} can't be a value because it has categories: use 'categoryNumber'"
            ))),
            // Excel reads it as an integer ([MS-OI29500] 2.1.1447).
            Some(ChartAxisCrossing::AxisValue(date))
                if date.fract() != 0.0 || ExcelDateTime::from_serial_datetime(date).is_err() =>
            {
                Err(invalid_arg(format!(
                    "The crossing of the {axis} must be a date without a time because it is a date axis, got the serial number {date}"
                )))
            }
            _ => Ok(()),
        }
    }
}

/// The settings of all axes of a chart.
#[derive(Default)]
pub(crate) struct ChartAxes {
    pub(crate) x: AxisSettings,
    pub(crate) y: AxisSettings,
    x2: AxisSettings,
    y2: AxisSettings,
}

impl ChartAxes {
    fn get(&self, id: AxisId) -> &AxisSettings {
        match id {
            AxisId::X => &self.x,
            AxisId::Y => &self.y,
            AxisId::X2 => &self.x2,
            AxisId::Y2 => &self.y2,
        }
    }

    /// Checks that the settings of each axis go together. The secondary axes are
    /// only in the file if a series uses them. `rust_xlsxwriter` 0.109.0 writes
    /// them as those of a chart of `secondary_type`, but with the defaults of
    /// `chart_type`, which differs in a combined chart.
    pub(crate) fn check(
        &self,
        chart_type: ChartType,
        secondary_type: Option<ChartType>,
    ) -> Result<()> {
        self.check_axis(chart_type, AxisId::X)?;
        self.check_axis(chart_type, AxisId::Y)?;
        let Some(secondary_type) = secondary_type else {
            return Ok(());
        };
        for id in [AxisId::X2, AxisId::Y2] {
            match AxisKind::of(secondary_type, id) {
                None => {}
                kind if kind == AxisKind::of(chart_type, id) => self.check_axis(chart_type, id)?,
                _ => self.get(id).check_no_kind_settings(id.name())?,
            }
        }
        Ok(())
    }

    fn check_axis(&self, chart_type: ChartType, id: AxisId) -> Result<()> {
        let axis = id.name();
        let settings = self.get(id);
        match AxisKind::of(chart_type, id) {
            None => return Ok(()),
            Some(AxisKind::Value) => {}
            Some(AxisKind::Category) => {
                // rust_xlsxwriter writes the secondary axis as a date axis if the
                // primary one is, whatever its own type.
                let primary = id.primary();
                let is_date_element = self.get(primary).is_date(chart_type);
                let is_date = settings.is_date(chart_type);
                if settings.is_date.is_some() && is_date != is_date_element {
                    return Err(invalid_arg(format!(
                        "The {axis} must be a date axis if the {} is one, and a text axis otherwise: call setDateAxis() for both",
                        primary.name()
                    )));
                }
                if is_date_element {
                    settings.check_no_text_settings(axis)?;
                }
                if is_date_element && is_date {
                    settings.check_dates(axis)?;
                } else {
                    settings.check_no_date_settings(axis)?;
                }
                settings.check_category_crossing(axis, is_date_element)?;
            }
        }
        settings.check_bounds(axis)
    }
}

/// An axis of a chart, for changing it.
struct AxisMut<'a> {
    id: AxisId,
    kind: AxisKind,
    chart_type: ChartType,
    axis: &'a mut ChartAxis,
    settings: &'a mut AxisSettings,
}

impl AxisMut<'_> {
    /// Checks that this is a value axis. `ability` says what only such an axis
    /// can do, e.g. `"have display units"`.
    fn check_has_values(&self, ability: &str) -> Result<()> {
        if self.kind == AxisKind::Value {
            return Ok(());
        }
        Err(invalid_arg(format!(
            "Only a value axis can {ability}, and the {} of this chart is a category axis",
            self.id.name()
        )))
    }

    /// Checks that this is a category axis, as `check_has_values()` does.
    fn check_has_categories(&self, ability: &str) -> Result<()> {
        if self.kind == AxisKind::Category {
            return Ok(());
        }
        Err(invalid_arg(format!(
            "Only a category axis can {ability}, and the {} of this chart is a value axis",
            self.id.name()
        )))
    }

    /// Why this category axis can't be a date axis, if it can't.
    fn no_dates_reason(&self) -> Option<&'static str> {
        match Group::of(self.chart_type) {
            // It takes the X axis for the one with the categories.
            _ if is_horizontal_bar(self.chart_type) => {
                Some("rust_xlsxwriter 0.109.0 can't write the date axis of a bar chart")
            }
            Group::Radar => Some("Radar charts have no date axis"),
            _ => None,
        }
    }

    /// Checks that this is a category axis that can be a date axis.
    fn check_can_have_dates(&self, ability: &str) -> Result<()> {
        self.check_has_categories(ability)?;
        self.no_dates_reason()
            .map_or(Ok(()), |reason| Err(invalid_arg(reason)))
    }

    /// Checks that this is a value axis, or can be a date axis.
    fn check_has_scale(&self, ability: &str) -> Result<()> {
        if self.kind == AxisKind::Category && self.no_dates_reason().is_none() {
            return Ok(());
        }
        self.check_has_values(ability)
    }

    fn is_date(&self) -> bool {
        self.kind == AxisKind::Category && self.settings.is_date(self.chart_type)
    }
}

impl RuscChart {
    /// The axis with the name `axis`: `x`, `y`, `x2` or `y2`. Fails if charts of
    /// this type have no axes.
    fn axis(&mut self, axis: &str) -> Result<AxisMut<'_>> {
        let id = AxisId::from_name(axis).ok_or_else(|| {
            invalid_arg(format!(
                "Invalid chart axis: {axis}. Use 'x', 'y', 'x2' or 'y2'"
            ))
        })?;
        let chart_type = self.chart_type;
        let kind = AxisKind::of(chart_type, id)
            .ok_or_else(|| invalid_arg("Pie and doughnut charts have no axes"))?;
        let (axis, settings) = match id {
            AxisId::X => (self.chart.x_axis(), &mut self.axes.x),
            AxisId::Y => (self.chart.y_axis(), &mut self.axes.y),
            AxisId::X2 => (self.chart.x2_axis(), &mut self.axes.x2),
            AxisId::Y2 => (self.chart.y2_axis(), &mut self.axes.y2),
        };
        Ok(AxisMut {
            id,
            kind,
            chart_type,
            axis,
            settings,
        })
    }
}

/// Parses the unit of a date axis.
fn parse_date_unit_type(unit_type: &str) -> Result<ChartAxisDateUnitType> {
    ChartAxisDateUnitType::from_name(unit_type).ok_or_else(|| {
        invalid_arg(format!(
            "Invalid chart axis date unit type: {unit_type}. Use 'days', 'months' or 'years'"
        ))
    })
}

fn parse_tick_type(tick_type: &str) -> Result<ChartAxisTickType> {
    ChartAxisTickType::from_name(tick_type).ok_or_else(|| {
        invalid_arg(format!(
            "Invalid chart axis tick type: {tick_type}. Use 'none', 'inside', 'outside' or 'cross'"
        ))
    })
}

/// Checks a major or minor unit, which the file format wants above 0.
fn check_unit(name: &str, unit: f64) -> Result<f64> {
    if unit > 0.0 && unit.is_finite() {
        return Ok(unit);
    }
    Err(invalid_arg(format!(
        "{name} must be a finite number above 0, got {unit}"
    )))
}

/// Checks an interval of labels or ticks, an unsigned short in the file format.
fn check_interval(name: &str, interval: f64) -> Result<u16> {
    Ok(whole_number(name, interval, 1.0, f64::from(u16::MAX))? as u16)
}

/// Parses a `ChartAxisCrossing` of the JavaScript API.
fn parse_crossing(crossing: &str, value: Option<&Unknown<'_>>) -> Result<ChartAxisCrossing> {
    let parsed = match crossing {
        "automatic" => ChartAxisCrossing::Automatic,
        "min" => ChartAxisCrossing::Min,
        "max" => ChartAxisCrossing::Max,
        "categoryNumber" => {
            let number = match value {
                // SAFETY: `get_type()` established that this is a number.
                Some(value) if value.get_type()? == ValueType::Number => unsafe { value.cast()? },
                _ => {
                    return Err(invalid_arg(
                        "The chart axis crossing 'categoryNumber' needs a number",
                    ));
                }
            };
            let number = whole_number(
                "The category number of a chart axis crossing",
                number,
                1.0,
                f64::from(i32::MAX),
            )?;
            return Ok(ChartAxisCrossing::CategoryNumber(number as u32));
        }
        "axisValue" => {
            let value = match value {
                Some(value) if value.get_type()? == ValueType::Number => {
                    // SAFETY: `get_type()` established that this is a number.
                    let number = unsafe { value.cast()? };
                    finite_number("The value of a chart axis crossing", number)?
                }
                Some(value) if value.is_date()? => {
                    from_js_date("chart axis crossing", value)?.to_excel()
                }
                _ => {
                    return Err(invalid_arg(
                        "The chart axis crossing 'axisValue' needs a number or Date",
                    ));
                }
            };
            return Ok(ChartAxisCrossing::AxisValue(value));
        }
        _ => {
            return Err(invalid_arg(format!(
                "Invalid chart axis crossing: {crossing}. Use 'automatic', 'min', 'max', 'categoryNumber' or 'axisValue'"
            )));
        }
    };
    if value.is_some() {
        return Err(invalid_arg(format!(
            "The chart axis crossing '{crossing}' takes no value"
        )));
    }
    Ok(parsed)
}

/// The axes, reached through `chart.xAxis()`, `yAxis()`, `x2Axis()` and
/// `y2Axis()` in JavaScript. The first argument is `x`, `y`, `x2` or `y2`.
#[napi]
impl RuscChart {
    /// Set the title of an axis to a text or the cell of a reference such as
    /// `=Sheet1!$A$1`. An empty string removes it.
    #[napi]
    pub fn set_axis_name(&mut self, axis: String, name: String) -> Result<()> {
        let axis = self.axis(&axis)?;
        let name = axis.settings.name.replace("a chart axis title", &name)?;
        axis.axis.set_name(&name);
        Ok(())
    }

    /// Set the font of the title of an axis. The chart keeps a copy.
    #[napi]
    pub fn set_axis_name_font(&mut self, axis: String, font: &RuscChartFont) -> Result<()> {
        self.axis(&axis)?.axis.set_name_font(&font.font);
        Ok(())
    }

    /// Set the fill and border of the title of an axis. The chart keeps a copy.
    #[napi]
    pub fn set_axis_name_format(
        &mut self,
        axis: String,
        format: RuscChartFormatLike,
    ) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.axis.set_name_format(&mut to_chart_format(&format)?);
        Ok(())
    }

    /// Set the position of the title of an axis, with a layout that has no
    /// dimensions. The chart keeps a copy.
    #[napi]
    pub fn set_axis_label_layout(&mut self, axis: String, layout: &RuscChartLayout) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.axis
            .set_label_layout(layout.position_only("a chart axis title")?);
        Ok(())
    }

    /// Set the font of the labels of an axis. The chart keeps a copy.
    #[napi]
    pub fn set_axis_font(&mut self, axis: String, font: &RuscChartFont) -> Result<()> {
        self.axis(&axis)?.axis.set_font(&font.font);
        Ok(())
    }

    /// Set the line of an axis and the fill of its labels. The chart keeps a copy.
    #[napi]
    pub fn set_axis_format(&mut self, axis: String, format: RuscChartFormatLike) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.axis.set_format(&mut to_chart_format(&format)?);
        Ok(())
    }

    /// Set the number format of the labels of an axis, e.g. "0.00". An empty
    /// string goes back to the one of the cells.
    #[napi]
    pub fn set_axis_num_format(&mut self, axis: String, num_format: String) -> Result<()> {
        self.axis(&axis)?.axis.set_num_format(num_format);
        Ok(())
    }

    /// Make a category axis a date axis, or a text axis
    #[napi]
    pub fn set_date_axis(&mut self, axis: String, enable: bool) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_can_have_dates("be a date axis")?;
        axis.axis.set_date_axis(enable);
        axis.settings.is_date = Some(enable);
        Ok(())
    }

    /// Make a category axis a text axis, or let Excel choose
    #[napi]
    pub fn set_text_axis(&mut self, axis: String, enable: bool) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_categories("be a text axis")?;
        // rust_xlsxwriter would make it an automatic date axis.
        if axis.is_date() {
            return Err(invalid_arg(format!(
                "The {} is a date axis: call setDateAxis(false) to make it a text axis",
                axis.id.name()
            )));
        }
        axis.axis.set_text_axis(enable);
        axis.settings.is_date = Some(false);
        Ok(())
    }

    /// Let Excel choose whether a date axis has dates or texts, or not
    #[napi]
    pub fn set_automatic_axis(&mut self, axis: String, enable: bool) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_categories("have an automatic type")?;
        // rust_xlsxwriter 0.109.0 does the opposite for other category axes.
        if !axis.is_date() {
            return Err(invalid_arg(format!(
                "The {} isn't a date axis: call setTextAxis(false) to make it automatic",
                axis.id.name()
            )));
        }
        axis.axis.set_automatic_axis(enable);
        Ok(())
    }

    /// Set where the other axis crosses this one: 'automatic', 'min', 'max',
    /// 'categoryNumber' with a number from 1, or 'axisValue' with a number or Date
    #[napi]
    pub fn set_axis_crossing(
        &mut self,
        axis: String,
        crossing: String,
        #[napi(ts_arg_type = "number | Date")] value: Option<Unknown>,
    ) -> Result<()> {
        let axis = self.axis(&axis)?;
        let crossing = parse_crossing(&crossing, value.as_ref())?;
        if matches!(crossing, ChartAxisCrossing::CategoryNumber(_)) {
            axis.check_has_categories("have a crossing at a category number")?;
        }
        axis.axis.set_crossing(crossing);
        axis.settings.crossing = Some(crossing);
        Ok(())
    }

    /// Reverse the direction of an axis
    #[napi]
    pub fn set_axis_reverse(&mut self, axis: String) -> Result<()> {
        self.axis(&axis)?.axis.set_reverse();
        Ok(())
    }

    /// Set the largest value of a value or date axis
    #[napi]
    pub fn set_axis_max(&mut self, axis: String, max: f64) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_scale("have a maximum")?;
        let max = finite_number("The maximum of a chart axis", max)?;
        axis.axis.set_max(max);
        axis.settings.max = Some(max);
        Ok(())
    }

    /// Set the smallest value of a value or date axis
    #[napi]
    pub fn set_axis_min(&mut self, axis: String, min: f64) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_scale("have a minimum")?;
        let min = finite_number("The minimum of a chart axis", min)?;
        axis.axis.set_min(min);
        axis.settings.min = Some(min);
        Ok(())
    }

    /// Set the last date of a date axis, or of a value axis with dates: a `Date`
    /// read as UTC, a Unix timestamp in seconds, an ISO 8601 string or the parts
    /// of a date
    #[napi]
    pub fn set_axis_max_date(
        &mut self,
        axis: String,
        #[napi(ts_arg_type = "Date | number | string | RuscDatetimeParts")] date: Unknown,
    ) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_scale("have a maximum")?;
        let date = datetime_from_js("chart axis date", &date)?;
        axis.axis.set_max_date(&date);
        axis.settings.max = Some(date.to_excel());
        Ok(())
    }

    /// Set the first date of a date axis, in the forms of `setAxisMaxDate()`
    #[napi]
    pub fn set_axis_min_date(
        &mut self,
        axis: String,
        #[napi(ts_arg_type = "Date | number | string | RuscDatetimeParts")] date: Unknown,
    ) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_scale("have a minimum")?;
        let date = datetime_from_js("chart axis date", &date)?;
        axis.axis.set_min_date(&date);
        axis.settings.min = Some(date.to_excel());
        Ok(())
    }

    /// Set the distance between the major units of a value or date axis
    #[napi]
    pub fn set_axis_major_unit(&mut self, axis: String, unit: f64) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_scale("have a major unit")?;
        let unit = check_unit("The major unit of a chart axis", unit)?;
        axis.axis.set_major_unit(unit);
        axis.settings.major_unit = Some(unit);
        Ok(())
    }

    /// Set the distance between the minor units of a value or date axis
    #[napi]
    pub fn set_axis_minor_unit(&mut self, axis: String, unit: f64) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_scale("have a minor unit")?;
        let unit = check_unit("The minor unit of a chart axis", unit)?;
        axis.axis.set_minor_unit(unit);
        axis.settings.minor_unit = Some(unit);
        Ok(())
    }

    /// Set whether the major unit of a date axis is in 'days', 'months' or
    /// 'years'
    #[napi]
    pub fn set_axis_major_unit_date_type(&mut self, axis: String, unit_type: String) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_can_have_dates("have a date unit type")?;
        axis.axis
            .set_major_unit_date_type(parse_date_unit_type(&unit_type)?);
        axis.settings.has_date_unit_type = true;
        Ok(())
    }

    /// Set whether the minor unit of a date axis is in 'days', 'months' or
    /// 'years'
    #[napi]
    pub fn set_axis_minor_unit_date_type(&mut self, axis: String, unit_type: String) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_can_have_dates("have a date unit type")?;
        axis.axis
            .set_minor_unit_date_type(parse_date_unit_type(&unit_type)?);
        axis.settings.has_date_unit_type = true;
        Ok(())
    }

    /// Show the numbers of a value axis in a unit such as 'millions', with a
    /// label that names it
    #[napi]
    pub fn set_axis_display_unit_type(&mut self, axis: String, unit_type: String) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_values("have display units")?;
        let parsed = ChartAxisDisplayUnitType::from_name(&unit_type).ok_or_else(|| {
            invalid_arg(format!(
                "Invalid chart axis display unit type: {unit_type}. Use 'none', 'hundreds', 'thousands', 'tenThousands', 'hundredThousands', 'millions', 'tenMillions', 'hundredMillions', 'billions' or 'trillions'"
            ))
        })?;
        axis.axis.set_display_unit_type(parsed);
        axis.settings.has_display_units = parsed != ChartAxisDisplayUnitType::None;
        Ok(())
    }

    /// Show or hide the label with the display units, after
    /// `setAxisDisplayUnitType()`
    #[napi]
    pub fn set_axis_display_units_visible(&mut self, axis: String, enable: bool) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_values("have display units")?;
        // Setting the units shows the label again.
        if !axis.settings.has_display_units {
            return Err(invalid_arg(format!(
                "The {} has no display units: call setDisplayUnitType() first",
                axis.id.name()
            )));
        }
        axis.axis.set_display_units_visible(enable);
        Ok(())
    }

    /// Show or hide the major gridlines of an axis
    #[napi]
    pub fn set_axis_major_gridlines(&mut self, axis: String, enable: bool) -> Result<()> {
        self.axis(&axis)?.axis.set_major_gridlines(enable);
        Ok(())
    }

    /// Show or hide the minor gridlines of an axis
    #[napi]
    pub fn set_axis_minor_gridlines(&mut self, axis: String, enable: bool) -> Result<()> {
        self.axis(&axis)?.axis.set_minor_gridlines(enable);
        Ok(())
    }

    /// Show the major gridlines of an axis with a line. The chart keeps a copy.
    #[napi]
    pub fn set_axis_major_gridlines_line(
        &mut self,
        axis: String,
        line: &RuscChartLine,
    ) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.axis.set_major_gridlines_line(line.checked()?);
        Ok(())
    }

    /// Show the minor gridlines of an axis with a line. The chart keeps a copy.
    #[napi]
    pub fn set_axis_minor_gridlines_line(
        &mut self,
        axis: String,
        line: &RuscChartLine,
    ) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.axis.set_minor_gridlines_line(line.checked()?);
        Ok(())
    }

    /// Set where the labels of an axis are: 'nextTo', 'high', 'low' or 'none'
    #[napi]
    pub fn set_axis_label_position(&mut self, axis: String, position: String) -> Result<()> {
        let axis = self.axis(&axis)?;
        let position = ChartAxisLabelPosition::from_name(&position).ok_or_else(|| {
            invalid_arg(format!(
                "Invalid chart axis label position: {position}. Use 'nextTo', 'high', 'low' or 'none'"
            ))
        })?;
        axis.axis.set_label_position(position);
        Ok(())
    }

    /// Set the alignment of the labels of a text axis: 'center', 'left' or
    /// 'right'
    #[napi]
    pub fn set_axis_label_alignment(&mut self, axis: String, alignment: String) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_categories("have a label alignment")?;
        let alignment = ChartAxisLabelAlignment::from_name(&alignment).ok_or_else(|| {
            invalid_arg(format!(
                "Invalid chart axis label alignment: {alignment}. Use 'center', 'left' or 'right'"
            ))
        })?;
        axis.axis.set_label_alignment(alignment);
        axis.settings.has_label_alignment = alignment != ChartAxisLabelAlignment::Center;
        Ok(())
    }

    /// Place the categories between the tick marks of a category axis, or on them
    #[napi]
    pub fn set_axis_position_between_ticks(&mut self, axis: String, enable: bool) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_categories("have a position relative to the tick marks")?;
        axis.axis.set_position_between_ticks(enable);
        axis.settings.has_tick_position = true;
        Ok(())
    }

    /// Set how many categories of a text axis have one label, from 1 to 65535
    #[napi]
    pub fn set_axis_label_interval(&mut self, axis: String, interval: f64) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_categories("have a label interval")?;
        let interval = check_interval("The label interval of a chart axis", interval)?;
        axis.axis.set_label_interval(interval);
        axis.settings.has_label_interval = interval > 1;
        Ok(())
    }

    /// Set how many categories of a text axis have one tick mark, from 1 to 65535
    #[napi]
    pub fn set_axis_tick_interval(&mut self, axis: String, interval: f64) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_categories("have a tick interval")?;
        let interval = check_interval("The tick interval of a chart axis", interval)?;
        axis.axis.set_tick_interval(interval);
        axis.settings.has_tick_interval = interval > 1;
        Ok(())
    }

    /// Set the major tick marks of an axis: 'none', 'inside', 'outside' or
    /// 'cross'
    #[napi]
    pub fn set_axis_major_tick_type(&mut self, axis: String, tick_type: String) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.axis.set_major_tick_type(parse_tick_type(&tick_type)?);
        Ok(())
    }

    /// Set the minor tick marks of an axis: 'none', 'inside', 'outside' or
    /// 'cross'
    #[napi]
    pub fn set_axis_minor_tick_type(&mut self, axis: String, tick_type: String) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.axis.set_minor_tick_type(parse_tick_type(&tick_type)?);
        Ok(())
    }

    /// Give a value axis a logarithmic scale with a base from 2 to 1000
    #[napi]
    pub fn set_axis_log_base(&mut self, axis: String, base: f64) -> Result<()> {
        let axis = self.axis(&axis)?;
        axis.check_has_values("have a logarithmic scale")?;
        let base = whole_number("The logarithm base of a chart axis", base, 2.0, 1000.0)?;
        axis.axis.set_log_base(base as u16);
        axis.settings.has_log_base = true;
        Ok(())
    }

    /// Hide an axis with its labels, or show it
    #[napi]
    pub fn set_axis_hidden(&mut self, axis: String, enable: bool) -> Result<()> {
        self.axis(&axis)?.axis.set_hidden(enable);
        Ok(())
    }
}
