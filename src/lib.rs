// Module declarations
mod button;
mod chart;
mod chart_axis;
mod chart_combine;
mod chart_error_bars;
mod chart_format;
mod chart_legend;
mod chart_range;
mod chart_series;
mod chart_trendline;
mod conditional_format;
mod datetime;
mod drawing;
mod filter;
mod format;
mod formula;
mod header_footer;
mod image;
mod memory;
mod note;
mod pivot_table;
mod properties;
mod protection;
mod richtext;
mod save;
mod shape;
mod shared;
mod sheet_range;
mod sparkline;
mod table;
mod url;
mod utility;
mod utils;
mod validation;
mod workbook;
mod worksheet;

// Re-export public API
pub use button::RuscButton;
pub use chart::RuscChart;
pub use chart_error_bars::RuscChartErrorBars;
pub use chart_format::{
    RuscChartFont, RuscChartFormat, RuscChartGradientFill, RuscChartGradientStop, RuscChartLayout,
    RuscChartLine, RuscChartPatternFill, RuscChartSolidFill,
};
pub use chart_legend::RuscChartDataTable;
pub use chart_series::{RuscChartDataLabel, RuscChartMarker, RuscChartPoint, RuscChartSeries};
pub use chart_trendline::RuscChartTrendline;
pub use conditional_format::{
    RuscConditionalFormat2ColorScale, RuscConditionalFormat3ColorScale,
    RuscConditionalFormatAverage, RuscConditionalFormatBlank, RuscConditionalFormatCell,
    RuscConditionalFormatCustomIcon, RuscConditionalFormatDataBar, RuscConditionalFormatDate,
    RuscConditionalFormatDuplicate, RuscConditionalFormatError, RuscConditionalFormatFormula,
    RuscConditionalFormatIconSet, RuscConditionalFormatText, RuscConditionalFormatTop,
};
pub use datetime::{RuscDatetimeParts, RuscTimeParts};
pub use filter::RuscFilterCondition;
pub use format::RuscFormat;
pub use formula::{RuscFormula, RuscFormulaData};
pub use image::RuscImage;
pub use note::RuscNote;
pub use pivot_table::{RuscPivotTable, RuscPivotTableValueField};
pub use properties::RuscDocProperties;
pub use protection::RuscProtectionOptions;
pub use richtext::RuscRichText;
pub use shape::{
    RuscShape, RuscShapeFont, RuscShapeFormat, RuscShapeGradientFill, RuscShapeGradientStop,
    RuscShapeLine, RuscShapePatternFill, RuscShapeSolidFill, RuscShapeText,
};
pub use sparkline::RuscSparkline;
pub use table::{RuscTable, RuscTableColumn};
pub use url::RuscUrlData;
pub use utility::{
    cell_autofit_width, cell_range, cell_range_absolute, check_name, check_sheet_name,
    column_name_to_number, column_number_to_name, quote_sheet_name, row_col_to_cell,
    row_col_to_cell_absolute, worksheet_range, worksheet_range_absolute,
};
pub use validation::RuscDataValidation;
pub use workbook::RuscWorkbook;
pub use worksheet::RuscWorksheet;

use napi_derive::napi;

/// Returns [currentBytes, peakBytes] of Rust allocator usage.
/// Useful for profiling memory consumption of the native layer.
///
/// @example
/// const [current, peak] = rustMemoryStats();
/// console.log(`Rust heap: ${(current / 1024 / 1024).toFixed(2)} MB (peak: ${(peak / 1024 / 1024).toFixed(2)} MB)`);
#[napi]
pub fn rust_memory_stats() -> (f64, f64) {
    let (current, peak) = memory::get_stats();
    (current as f64, peak as f64)
}

/// Resets peak memory tracking to the current allocation level.
/// Call before a section you want to measure.
///
/// @example
/// rustMemoryResetPeak();
/// // ... do work ...
/// const [current, peak] = rustMemoryStats();
#[napi]
pub fn rust_memory_reset_peak() {
    memory::reset_peak();
}
