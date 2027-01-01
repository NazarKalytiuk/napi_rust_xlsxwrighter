//! Combining two charts of different types, such as columns with a line. See
//! `chart.rs` for how charts are built up.
//!
//! `rust_xlsxwriter` keeps a copy of the second chart, and writes only its series
//! and the settings that belong to its type, such as drop lines. It doesn't check
//! which types go together. [MS-XLS] 2.2.3.5 lists what Excel can plot on the
//! same axes.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::ChartType;

use crate::chart::RuscChart;
use crate::chart_series::{SeriesPlacement, check_gaps};
use crate::utils::invalid_arg;

/// The chart types that Excel tells apart when it combines them.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Plot {
    Area,
    Bar,
    Column,
    Doughnut,
    FilledRadar,
    /// Line and stock charts, which are lines with other extras
    Line,
    Pie,
    Radar,
    Scatter,
}

impl Plot {
    fn of(chart_type: ChartType) -> Self {
        match chart_type {
            ChartType::Area | ChartType::AreaStacked | ChartType::AreaPercentStacked => Self::Area,
            ChartType::Bar | ChartType::BarStacked | ChartType::BarPercentStacked => Self::Bar,
            ChartType::Column | ChartType::ColumnStacked | ChartType::ColumnPercentStacked => {
                Self::Column
            }
            ChartType::Doughnut => Self::Doughnut,
            ChartType::Line
            | ChartType::LineStacked
            | ChartType::LinePercentStacked
            | ChartType::Stock => Self::Line,
            ChartType::Pie => Self::Pie,
            ChartType::Radar | ChartType::RadarWithMarkers => Self::Radar,
            ChartType::RadarFilled => Self::FilledRadar,
            ChartType::Scatter
            | ChartType::ScatterStraight
            | ChartType::ScatterStraightWithMarkers
            | ChartType::ScatterSmooth
            | ChartType::ScatterSmoothWithMarkers => Self::Scatter,
        }
    }

    /// The name of the chart types in errors.
    fn name(self) -> &'static str {
        match self {
            Self::Area => "area",
            Self::Bar => "bar",
            Self::Column => "column",
            Self::Doughnut => "doughnut",
            Self::FilledRadar => "filled radar",
            Self::Line => "line or stock",
            Self::Pie => "pie",
            Self::Radar => "radar",
            Self::Scatter => "scatter",
        }
    }

    /// Whether charts of this type have no axes.
    fn is_round(self) -> bool {
        matches!(self, Self::Doughnut | Self::Pie)
    }

    /// Checks that Excel can plot this and another type on the same axes, the
    /// primary or secondary ones. `axis` says which in errors.
    fn check_shares_axes(self, other: Self, axis: &str) -> Result<()> {
        let can_share =
            |plot| matches!(plot, Self::Area | Self::Column | Self::Line | Self::Scatter);
        if self != other
            && ((self.is_round() && other.is_round()) || (can_share(self) && can_share(other)))
        {
            return Ok(());
        }
        let charts = if self == other {
            format!("two {} charts", self.name())
        } else {
            format!("{} and {} charts", self.name(), other.name())
        };
        Err(invalid_arg(format!(
            "Excel can't plot {charts} on the same axes, and both have a series on the {axis} axis: use setSecondaryAxis() for one of them"
        )))
    }
}

/// What is known about the second chart of a combined one.
pub(crate) struct CombinedChart {
    pub(crate) chart_type: ChartType,
    pub(crate) series: Vec<SeriesPlacement>,
}

impl CombinedChart {
    pub(crate) fn has_secondary_series(&self) -> bool {
        has_secondary_series(&self.series)
    }

    /// Checks the series of the first chart on the secondary axes, which can be
    /// added after the charts were combined.
    pub(crate) fn check(
        &self,
        first_type: ChartType,
        first_series: &[SeriesPlacement],
    ) -> Result<()> {
        if !has_secondary_series(first_series) {
            return Ok(());
        }
        let (first, second) = (Plot::of(first_type), Plot::of(self.chart_type));
        // rust_xlsxwriter 0.109.0 writes the secondary axes for the second chart,
        // also if only the first one uses them.
        if second == Plot::Scatter {
            return Err(invalid_arg(
                "A chart can't have a series on the secondary axis if it is combined with a scatter chart",
            ));
        }
        if self.has_secondary_series() {
            first.check_shares_axes(second, "secondary")?;
        }
        Ok(())
    }
}

pub(crate) fn has_secondary_series(series: &[SeriesPlacement]) -> bool {
    series.iter().any(|series| series.on_secondary_axis)
}

#[napi]
impl RuscChart {
    /// Combine the chart with a copy of a second one of another type. Only the
    /// series of the second chart and the settings of its type are used; the
    /// title, legend, axes and other settings are those of this chart.
    #[napi]
    pub fn combine(&mut self, chart: &RuscChart) -> Result<()> {
        if self.combined.is_some() || chart.combined.is_some() {
            return Err(invalid_arg(
                "Only two charts can be combined, and one of them is already combined",
            ));
        }
        let (first, second) = (Plot::of(self.chart_type), Plot::of(chart.chart_type));
        // rust_xlsxwriter writes the axes of the first chart only.
        if first == Plot::Scatter || (first.is_round() && !second.is_round()) {
            return Err(invalid_arg(format!(
                "A {} chart can't be the first of two combined charts: combine the other one with it",
                first.name()
            )));
        }
        if chart.series.is_empty() {
            return Err(invalid_arg(
                "The second of two combined charts needs a series: add it before calling combine()",
            ));
        }
        // rust_xlsxwriter 0.109.0 only looks for them in the first chart.
        if chart
            .series
            .iter()
            .any(SeriesPlacement::is_deleted_from_legend)
        {
            return Err(invalid_arg(
                "deleteFromLegend() doesn't work for the series and trendlines of a second chart: call legend().deleteEntries() of the first one",
            ));
        }
        check_gaps(chart.chart_type, &chart.series)?;
        if !chart.series.iter().all(|series| series.on_secondary_axis) {
            first.check_shares_axes(second, "primary")?;
        } else if chart.chart_type == ChartType::Stock && chart.has_high_low_lines {
            return Err(invalid_arg(
                "rust_xlsxwriter 0.109.0 can't write the high-low lines of a stock chart with all series on the secondary axis",
            ));
        }
        self.chart.combine(&chart.chart);
        self.combined = Some(CombinedChart {
            chart_type: chart.chart_type,
            series: chart.series.clone(),
        });
        Ok(())
    }
}
