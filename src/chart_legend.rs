//! The legend and the data table of charts. See `chart.rs` for how charts are
//! built up.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{ChartDataTable, ChartFormat, ChartLegendPosition, ChartType};

use crate::chart::RuscChart;
use crate::chart_combine::CombinedChart;
use crate::chart_format::{RuscChartFont, RuscChartFormatLike, RuscChartLayout, to_chart_format};
use crate::chart_series::{Group, SeriesPlacement, TrendlineEntry};
use crate::drawing::{FromName, impl_from_name};
use crate::utils::{invalid_arg, whole_number};

impl_from_name!([ChartLegendPosition], {
    "right" => Right,
    "left" => Left,
    "top" => Top,
    "bottom" => Bottom,
    "topRight" => TopRight,
});

/// The settings of a legend that are checked together with others.
#[derive(Default)]
pub(crate) struct LegendSettings {
    is_hidden: bool,
    has_overlay: bool,
    has_format: bool,
    /// The deleted entries in ascending order.
    deleted_entries: Vec<usize>,
}

impl LegendSettings {
    /// Checks the settings against each other and the series of both charts.
    pub(crate) fn check(
        &self,
        chart_type: ChartType,
        series: &[SeriesPlacement],
        combined: Option<&CombinedChart>,
    ) -> Result<()> {
        if self.is_hidden {
            return Ok(());
        }
        // rust_xlsxwriter 0.109.0 writes the two elements in the wrong order.
        if self.has_overlay && self.has_format {
            return Err(invalid_arg(
                "rust_xlsxwriter 0.109.0 can't write a legend with both a format and an overlay: use only one of them",
            ));
        }
        let Some(last) = self.deleted_entries.last() else {
            return check_deleted_series(series, combined);
        };
        // It ignores them if there are deleted entries.
        if series.iter().any(SeriesPlacement::is_deleted_from_legend) {
            return Err(invalid_arg(
                "deleteEntries() of the legend replaces deleteFromLegend() of the series and trendlines: use only one of them",
            ));
        }
        if let Some(count) = entry_count(chart_type, series, combined)
            && *last >= count
        {
            return Err(invalid_arg(format!(
                "The legend has no entry {last} to delete: it has {count}, counted from 0"
            )));
        }
        Ok(())
    }
}

/// Checks that `rust_xlsxwriter` 0.109.0 deletes the entries of the series and
/// trendlines that were asked for, and not others.
fn check_deleted_series(
    series: &[SeriesPlacement],
    combined: Option<&CombinedChart>,
) -> Result<()> {
    if combined.is_some() {
        // It doesn't count the series of the second chart, which come before the
        // trendlines.
        if series
            .iter()
            .any(|series| series.trendline == TrendlineEntry::Deleted)
        {
            return Err(invalid_arg(
                "deleteFromLegend() doesn't work for the trendlines of a combined chart: call legend().deleteEntries()",
            ));
        }
    } else if has_single_series_with_points(series) && series[0].is_deleted_from_legend() {
        return Err(invalid_arg(
            "deleteFromLegend() doesn't work if the only series of a chart has formats for its points: the legend has the points then",
        ));
    }
    Ok(())
}

/// Whether the legend has the points of a series because they have formats of
/// their own, instead of the series and its trendline ([MS-XLS] 2.2.3.8).
fn has_single_series_with_points(series: &[SeriesPlacement]) -> bool {
    matches!(series, [series] if series.has_points)
}

/// How many entries the legend has, or `None` if that isn't known.
///
/// It has one for each series and then one for each trendline, or one for each
/// point in pie and doughnut charts and if the points of a single series have
/// formats of their own.
fn entry_count(
    chart_type: ChartType,
    series: &[SeriesPlacement],
    combined: Option<&CombinedChart>,
) -> Option<usize> {
    let has_points = |chart_type| matches!(Group::of(chart_type), Group::Pie | Group::Doughnut);
    let second = combined.map_or(&[][..], |combined| &combined.series);
    let all = || series.iter().chain(second);
    match combined {
        // Both kinds of entries.
        Some(combined) if has_points(chart_type) != has_points(combined.chart_type) => None,
        _ if has_points(chart_type)
            || (second.is_empty() && has_single_series_with_points(series)) =>
        {
            all()
                .map(|series| series.point_count)
                .collect::<Option<Vec<_>>>()?
                .into_iter()
                .max()
        }
        _ => {
            let trendlines = all().filter(|series| series.trendline != TrendlineEntry::None);
            Some(all().count() + trendlines.count())
        }
    }
}

/// The legend, reached through `chart.legend()` in JavaScript.
#[napi]
impl RuscChart {
    /// Hide the chart legend
    #[napi]
    pub fn set_legend_hidden(&mut self) -> Result<()> {
        self.chart.legend().set_hidden();
        self.legend.is_hidden = true;
        Ok(())
    }

    /// Set the position of the legend: 'right', 'left', 'top', 'bottom' or
    /// 'topRight'
    #[napi]
    pub fn set_legend_position(&mut self, position: String) -> Result<()> {
        let position = ChartLegendPosition::from_name(&position).ok_or_else(|| {
            invalid_arg(format!(
                "Invalid chart legend position: {position}. Use 'right', 'left', 'top', 'bottom' or 'topRight'"
            ))
        })?;
        self.chart.legend().set_position(position);
        Ok(())
    }

    /// Let the legend overlap the plot area, or not
    #[napi]
    pub fn set_legend_overlay(&mut self, enable: bool) {
        self.chart.legend().set_overlay(enable);
        self.legend.has_overlay = enable;
    }

    /// Set the position and size of the legend. The chart keeps a copy.
    #[napi]
    pub fn set_legend_layout(&mut self, layout: &RuscChartLayout) {
        self.chart.legend().set_layout(&layout.layout);
    }

    /// Set the fill and border of the legend. The chart keeps a copy.
    #[napi]
    pub fn set_legend_format(&mut self, format: RuscChartFormatLike) -> Result<()> {
        let mut format = to_chart_format(&format)?;
        self.legend.has_format = format != ChartFormat::new();
        self.chart.legend().set_format(&mut format);
        Ok(())
    }

    /// Set the font of the legend. The chart keeps a copy.
    #[napi]
    pub fn set_legend_font(&mut self, font: &RuscChartFont) {
        self.chart.legend().set_font(&font.font);
    }

    /// Leave entries out of the legend by their numbers from 0. An empty list
    /// shows all of them again.
    #[napi]
    pub fn delete_legend_entries(&mut self, entries: Vec<f64>) -> Result<()> {
        let mut entries = entries
            .into_iter()
            .map(|entry| {
                // Excel's limit for the index ([MS-OI29500] 2.1.1482).
                let entry = whole_number(
                    "The number of a chart legend entry",
                    entry,
                    0.0,
                    f64::from(i32::MAX),
                )?;
                Ok(entry as usize)
            })
            .collect::<Result<Vec<_>>>()?;
        // Excel doesn't take the same entry twice.
        entries.sort_unstable();
        entries.dedup();
        self.chart.legend().delete_entries(&entries);
        self.legend.deleted_entries = entries;
        Ok(())
    }
}

/// A table with the values of a chart, which is below its plot area.
#[napi]
pub struct RuscChartDataTable {
    table: ChartDataTable,
}

impl Default for RuscChartDataTable {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartDataTable {
    /// Create a data table with all borders and without legend keys
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartDataTable {
            table: ChartDataTable::new(),
        }
    }

    /// Show or hide the horizontal borders between the cells
    #[napi]
    pub fn show_horizontal_borders(&mut self, enable: bool) -> &Self {
        self.table = self.table.clone().show_horizontal_borders(enable);
        self
    }

    /// Show or hide the vertical borders between the cells
    #[napi]
    pub fn show_vertical_borders(&mut self, enable: bool) -> &Self {
        self.table = self.table.clone().show_vertical_borders(enable);
        self
    }

    /// Show or hide the border around the table
    #[napi]
    pub fn show_outline_borders(&mut self, enable: bool) -> &Self {
        self.table = self.table.clone().show_outline_borders(enable);
        self
    }

    /// Show or hide the legend keys next to the names of the series
    #[napi]
    pub fn show_legend_keys(&mut self, enable: bool) -> &Self {
        self.table = self.table.clone().show_legend_keys(enable);
        self
    }

    /// Set the fill and the lines of the table. The table keeps a copy.
    #[napi]
    pub fn set_format(&mut self, format: RuscChartFormatLike) -> Result<&Self> {
        let mut format = to_chart_format(&format)?;
        self.table = self.table.clone().set_format(&mut format);
        Ok(self)
    }

    /// Set the font of the table. The table keeps a copy.
    #[napi]
    pub fn set_font(&mut self, font: &RuscChartFont) -> &Self {
        self.table = self.table.clone().set_font(&font.font);
        self
    }
}

/// Whether Excel shows a data table in charts of this type, and in combined ones
/// with a chart of this type ([MS-XLS] 2.2.3.14).
pub(crate) fn can_have_data_table(chart_type: ChartType) -> bool {
    !matches!(
        Group::of(chart_type),
        Group::Doughnut | Group::Pie | Group::Radar | Group::Scatter
    )
}

#[napi]
impl RuscChart {
    /// Show a data table below the plot area. The chart keeps a copy.
    #[napi]
    pub fn set_data_table(&mut self, table: &RuscChartDataTable) -> Result<()> {
        self.check_type(
            can_have_data_table,
            "Only area, bar, column, line and stock charts can have a data table",
        )?;
        self.chart.set_data_table(&table.table);
        self.has_data_table = true;
        Ok(())
    }
}
