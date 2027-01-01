//! The series of charts with their markers, points and data labels: value
//! classes that are copied when they are passed on. See `chart.rs` for how
//! charts are built up.
//!
//! `rust_xlsxwriter` writes most settings of a series for every type of chart,
//! also where the file format doesn't have them and Excel finds the file
//! corrupt. So a series is checked when it is added to a chart.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{
    ChartDataLabel, ChartDataLabelPosition, ChartFormat, ChartMarker, ChartMarkerType, ChartPoint,
    ChartSeries, ChartSolidFill, ChartTrendlineType, ChartType,
};

use crate::chart_error_bars::{RuscChartErrorBars, check_error_bars};
use crate::chart_format::{RuscChartFont, RuscChartFormatLike, has_solid_fill, to_chart_format};
use crate::chart_range::{ElementName, parse_data_range};
use crate::chart_trendline::{RuscChartTrendline, can_have_trendline};
use crate::drawing::{FromName, impl_from_name};
use crate::utils::{invalid_arg, parse_color, whole_number};

/// The gap that `rust_xlsxwriter` takes for the default, and doesn't write.
const DEFAULT_GAP: u16 = 150;

impl_from_name!([ChartMarkerType], {
    "square" => Square,
    "diamond" => Diamond,
    "triangle" => Triangle,
    "x" => X,
    "star" => Star,
    "shortDash" => ShortDash,
    "longDash" => LongDash,
    "circle" => Circle,
    "plusSign" => PlusSign,
});

impl_from_name!([ChartDataLabelPosition], {
    "default" => Default,
    "center" => Center,
    "right" => Right,
    "left" => Left,
    "above" => Above,
    "below" => Below,
    "insideBase" => InsideBase,
    "insideEnd" => InsideEnd,
    "outsideEnd" => OutsideEnd,
    "bestFit" => BestFit,
});

/// The chart types that differ in the settings of their series or axes.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum Group {
    Area,
    /// Bar and column charts
    Bar,
    StackedBar,
    Doughnut,
    /// Line and stock charts, whose series are the same
    Line,
    Pie,
    Radar,
    Scatter,
}

impl Group {
    pub(crate) fn of(chart_type: ChartType) -> Self {
        match chart_type {
            ChartType::Area | ChartType::AreaStacked | ChartType::AreaPercentStacked => Self::Area,
            ChartType::Bar | ChartType::Column => Self::Bar,
            ChartType::BarStacked
            | ChartType::BarPercentStacked
            | ChartType::ColumnStacked
            | ChartType::ColumnPercentStacked => Self::StackedBar,
            ChartType::Doughnut => Self::Doughnut,
            ChartType::Line
            | ChartType::LineStacked
            | ChartType::LinePercentStacked
            | ChartType::Stock => Self::Line,
            ChartType::Pie => Self::Pie,
            ChartType::Radar | ChartType::RadarWithMarkers | ChartType::RadarFilled => Self::Radar,
            ChartType::Scatter
            | ChartType::ScatterStraight
            | ChartType::ScatterStraightWithMarkers
            | ChartType::ScatterSmooth
            | ChartType::ScatterSmoothWithMarkers => Self::Scatter,
        }
    }

    fn is_bar(self) -> bool {
        matches!(self, Self::Bar | Self::StackedBar)
    }

    /// The name of the chart types in errors.
    pub(crate) fn name(self) -> &'static str {
        match self {
            Self::Area => "area",
            Self::Bar => "bar and column",
            Self::StackedBar => "stacked bar and column",
            Self::Doughnut => "doughnut",
            Self::Line => "line and stock",
            Self::Pie => "pie",
            Self::Radar => "radar",
            Self::Scatter => "scatter",
        }
    }

    /// The positions of data labels besides the default one, as listed in
    /// [MS-OI29500] 2.1.1456. Excel takes no others.
    fn label_positions(self) -> &'static [&'static str] {
        match self {
            Self::Area | Self::Doughnut | Self::Radar => &[],
            Self::Bar => &["center", "insideBase", "insideEnd", "outsideEnd"],
            Self::StackedBar => &["center", "insideBase", "insideEnd"],
            Self::Line | Self::Scatter => &["center", "right", "left", "above", "below"],
            Self::Pie => &["center", "insideEnd", "outsideEnd", "bestFit"],
        }
    }

    fn check_label_position(self, position: &LabelPosition) -> Result<()> {
        let positions = self.label_positions();
        if position.position == ChartDataLabelPosition::Default
            || positions.contains(&position.name.as_str())
        {
            return Ok(());
        }
        let valid = if positions.is_empty() {
            "They only have the default one".to_string()
        } else {
            format!("Use 'default', '{}'", positions.join("', '"))
        };
        Err(invalid_arg(format!(
            "The data labels of {} charts can't have the position '{}'. {valid}",
            self.name(),
            position.name
        )))
    }
}

/// What the symbol of a marker is.
enum Symbol {
    Automatic,
    None,
    Type(ChartMarkerType),
}

/// The markers of a series.
///
/// A `ChartMarker` keeps its type when it is turned off or made automatic, so
/// the last setting is kept here instead.
#[napi]
pub struct RuscChartMarker {
    symbol: Option<Symbol>,
    size: Option<u8>,
    format: Option<ChartFormat>,
}

impl RuscChartMarker {
    fn checked(&self) -> Result<ChartMarker> {
        let mut marker = ChartMarker::new();
        match self.symbol {
            // rust_xlsxwriter would write a symbol without a value.
            None => {
                return Err(invalid_arg(
                    "A chart marker needs a type: call setType(), setAutomatic() or setNone()",
                ));
            }
            Some(Symbol::Automatic) => {
                if self.size.is_some() || self.format.is_some() {
                    return Err(invalid_arg(
                        "An automatic chart marker can't have a size or format: call setType()",
                    ));
                }
                marker.set_automatic();
            }
            Some(Symbol::None) => {
                marker.set_none();
            }
            Some(Symbol::Type(marker_type)) => {
                marker.set_type(marker_type);
            }
        }
        if let Some(size) = self.size {
            marker.set_size(size);
        }
        if let Some(format) = &self.format {
            marker.set_format(&mut format.clone());
        }
        Ok(marker)
    }
}

impl Default for RuscChartMarker {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartMarker {
    /// Create a marker, which needs a type, or to be automatic or none
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartMarker {
            symbol: None,
            size: None,
            format: None,
        }
    }

    /// Let Excel choose the type, size and format of the markers
    #[napi]
    pub fn set_automatic(&mut self) -> &Self {
        self.symbol = Some(Symbol::Automatic);
        self
    }

    /// Show no markers
    #[napi]
    pub fn set_none(&mut self) -> &Self {
        self.symbol = Some(Symbol::None);
        self
    }

    /// Set the type of the markers
    #[napi]
    pub fn set_type(&mut self, marker_type: String) -> Result<&Self> {
        let marker_type = ChartMarkerType::from_name(&marker_type).ok_or_else(|| {
            invalid_arg(format!(
                "Invalid chart marker type: {marker_type}. Use 'square', 'diamond', 'triangle', 'x', 'star', 'shortDash', 'longDash', 'circle' or 'plusSign'"
            ))
        })?;
        self.symbol = Some(Symbol::Type(marker_type));
        Ok(self)
    }

    /// Set the size of the markers, from 2 to 72
    #[napi]
    pub fn set_size(&mut self, size: f64) -> Result<&Self> {
        self.size = Some(whole_number("Chart marker size", size, 2.0, 72.0)? as u8);
        Ok(self)
    }

    /// Set the fill and border of the markers. The marker keeps a copy.
    #[napi]
    pub fn set_format(&mut self, format: RuscChartFormatLike) -> Result<&Self> {
        self.format = Some(to_chart_format(&format)?);
        Ok(self)
    }
}

/// The format of one point of a series.
#[napi]
pub struct RuscChartPoint {
    point: ChartPoint,
}

impl Default for RuscChartPoint {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartPoint {
    /// Create a point with the format of its series
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartPoint {
            point: ChartPoint::new(),
        }
    }

    /// Set the fill and border of the point. The point keeps a copy.
    #[napi]
    pub fn set_format(&mut self, format: RuscChartFormatLike) -> Result<&Self> {
        self.point = ChartPoint::new().set_format(&mut to_chart_format(&format)?);
        Ok(self)
    }
}

/// The position of a data label, with its name for errors.
#[derive(Clone)]
struct LabelPosition {
    name: String,
    position: ChartDataLabelPosition,
}

/// The data labels of a series, or the custom label of one of its points.
#[napi]
#[derive(Clone)]
pub struct RuscChartDataLabel {
    /// The label without its separator: a `ChartDataLabel` can't go back to a
    /// comma.
    label: ChartDataLabel,
    separator: char,
    position: LabelPosition,
    /// The text or cell of a custom label.
    value: ElementName,
    has_value: bool,
    is_hidden: bool,
    shows_value: bool,
    shows_category: bool,
    shows_percentage: bool,
    /// Whether it shows the series name or legend key.
    shows_series: bool,
    has_leader_lines: bool,
    has_num_format: bool,
    has_format: bool,
    /// Whether the font has a color, if there is a font.
    font_has_color: Option<bool>,
}

impl RuscChartDataLabel {
    fn to_label(&self) -> ChartDataLabel {
        let mut label = self.label.clone();
        label.set_separator(self.separator);
        label
    }

    /// The label as the one of all points of a series.
    fn series_label(&self) -> Result<ChartDataLabel> {
        if self.has_value || self.is_hidden {
            return Err(invalid_arg(
                "Only a custom data label can have a value or be hidden: use setCustomDataLabels()",
            ));
        }
        // rust_xlsxwriter 0.109.0 adds the value to such a label.
        if self.shows_series && !(self.shows_value || self.shows_category || self.shows_percentage)
        {
            return Err(invalid_arg(
                "The data labels of a series can't show only the series name or legend key: call showValue(), showCategoryName() or showPercentage() as well",
            ));
        }
        Ok(self.to_label())
    }

    /// The label as the one of a single point.
    fn custom_label(&self) -> Result<ChartDataLabel> {
        let label = self.to_label();
        // An empty label stands for the one of the series.
        if self.is_hidden || label == ChartDataLabel::new() {
            return Ok(label);
        }
        if self.has_leader_lines {
            return Err(invalid_arg(
                "A custom data label can't have leader lines: call showLeaderLines() on the data label of the series",
            ));
        }
        if !(self.shows_value || self.shows_category || self.shows_percentage || self.shows_series)
        {
            return Err(invalid_arg(
                "A custom data label needs something to show: call setValue(), showValue() or another show method, or setHidden()",
            ));
        }
        // rust_xlsxwriter 0.109.0 writes an empty format in front of the number
        // format, which must come first. It doesn't for a label with a value.
        if self.font_has_color == Some(false)
            && !self.has_format
            && self.has_num_format
            && !self.has_value
        {
            return Err(invalid_arg(
                "The font of a custom data label with a number format but without a value needs a color: call setColor()",
            ));
        }
        Ok(label)
    }
}

impl Default for RuscChartDataLabel {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartDataLabel {
    /// Create a data label. In a series it shows the value unless it is told to
    /// show something else.
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartDataLabel {
            label: ChartDataLabel::new(),
            separator: ',',
            position: LabelPosition {
                name: "default".to_string(),
                position: ChartDataLabelPosition::Default,
            },
            value: ElementName::default(),
            has_value: false,
            is_hidden: false,
            shows_value: false,
            shows_category: false,
            shows_percentage: false,
            shows_series: false,
            has_leader_lines: false,
            has_num_format: false,
            has_format: false,
            font_has_color: None,
        }
    }

    /// Show the value of the point
    #[napi]
    pub fn show_value(&mut self) -> &Self {
        self.label.show_value();
        self.shows_value = true;
        self
    }

    /// Show the category of the point
    #[napi]
    pub fn show_category_name(&mut self) -> &Self {
        self.label.show_category_name();
        self.shows_category = true;
        self
    }

    /// Show the Y value of the point, the same as `showValue()`
    #[napi]
    pub fn show_y_value(&mut self) -> &Self {
        self.show_value()
    }

    /// Show the X value of the point, the same as `showCategoryName()`
    #[napi]
    pub fn show_x_value(&mut self) -> &Self {
        self.show_category_name()
    }

    /// Show the name of the series
    #[napi]
    pub fn show_series_name(&mut self) -> &Self {
        self.label.show_series_name();
        self.shows_series = true;
        self
    }

    /// Show the legend key of the series
    #[napi]
    pub fn show_legend_key(&mut self) -> &Self {
        self.label.show_legend_key();
        self.shows_series = true;
        self
    }

    /// Show the percentage of the whole, in a pie or doughnut chart
    #[napi]
    pub fn show_percentage(&mut self) -> &Self {
        self.label.show_percentage();
        self.shows_percentage = true;
        self
    }

    /// Show lines from the points to labels that aren't next to them
    #[napi]
    pub fn show_leader_lines(&mut self) -> &Self {
        self.label.show_leader_lines();
        self.has_leader_lines = true;
        self
    }

    /// Set the position of the label. Which ones there are depends on the type
    /// of the chart.
    #[napi]
    pub fn set_position(&mut self, position: String) -> Result<&Self> {
        let parsed = ChartDataLabelPosition::from_name(&position).ok_or_else(|| {
            invalid_arg(format!(
                "Invalid chart data label position: {position}. Use 'default', 'center', 'right', 'left', 'above', 'below', 'insideBase', 'insideEnd', 'outsideEnd' or 'bestFit'"
            ))
        })?;
        self.label.set_position(parsed);
        self.position = LabelPosition {
            name: position,
            position: parsed,
        };
        Ok(self)
    }

    /// Set the fill and border of the label. The label keeps a copy.
    #[napi]
    pub fn set_format(&mut self, format: RuscChartFormatLike) -> Result<&Self> {
        let mut format = to_chart_format(&format)?;
        self.has_format = format != ChartFormat::new();
        self.label.set_format(&mut format);
        Ok(self)
    }

    /// Set the font of the label. The label keeps a copy.
    #[napi]
    pub fn set_font(&mut self, font: &RuscChartFont) -> &Self {
        self.label.set_font(&font.font);
        self.font_has_color = Some(font.has_color);
        self
    }

    /// Set the number format of the label, e.g. "0.00". An empty string goes
    /// back to the one of the cells.
    #[napi]
    pub fn set_num_format(&mut self, num_format: String) -> &Self {
        self.has_num_format = !num_format.is_empty();
        self.label.set_num_format(num_format);
        self
    }

    /// Set what separates the parts of the label: a comma, semicolon, period,
    /// newline or space
    #[napi]
    pub fn set_separator(&mut self, separator: String) -> Result<&Self> {
        self.separator = match separator.as_str() {
            "," => ',',
            ";" => ';',
            "." => '.',
            "\n" => '\n',
            " " => ' ',
            _ => {
                return Err(invalid_arg(format!(
                    "Invalid chart data label separator: {separator:?}. Use ',', ';', '.', '\\n' or ' '"
                )));
            }
        };
        Ok(self)
    }

    /// Set the text of a custom label, or the cell to take it from. An empty
    /// string goes back to the value of the point.
    #[napi]
    pub fn set_value(&mut self, value: String) -> Result<&Self> {
        let range = self.value.replace("a chart data label", &value)?;
        self.label.set_value(&range);
        self.has_value = !value.is_empty();
        self.shows_value = true;
        Ok(self)
    }

    /// Hide a custom label
    #[napi]
    pub fn set_hidden(&mut self) -> &Self {
        self.label.set_hidden();
        self.is_hidden = true;
        self
    }

    /// Copy the label
    #[napi]
    pub fn to_custom(&self) -> Self {
        self.clone()
    }
}

/// The entry of a trendline in the legend.
#[derive(Clone, Copy, Default, PartialEq, Eq)]
pub(crate) enum TrendlineEntry {
    /// There is no trendline.
    #[default]
    None,
    Shown,
    Deleted,
}

/// The settings of a series that affect the other series of its chart.
#[derive(Clone, Copy, Default)]
pub(crate) struct SeriesPlacement {
    pub(crate) on_secondary_axis: bool,
    gap: Option<u16>,
    pub(crate) deleted_from_legend: bool,
    /// How many points the values have, if that is known.
    pub(crate) point_count: Option<usize>,
    /// Whether points have formats of their own.
    pub(crate) has_points: bool,
    pub(crate) trendline: TrendlineEntry,
}

impl SeriesPlacement {
    /// Whether the series or its trendline is deleted from the legend.
    pub(crate) fn is_deleted_from_legend(&self) -> bool {
        self.deleted_from_legend || self.trendline == TrendlineEntry::Deleted
    }
}

/// Checks that `rust_xlsxwriter` 0.109.0 writes the settings of each series for
/// the right one. It writes the series of the primary axis first.
pub(crate) fn check_series_placement(
    chart_type: ChartType,
    series: &[SeriesPlacement],
) -> Result<()> {
    if !series.is_empty() && series.iter().all(|series| series.on_secondary_axis) {
        return Err(invalid_arg(
            "A chart needs a series on the primary axis: call setSecondaryAxis() only for some of them",
        ));
    }

    // It counts the legend entries in the order in which the series were added.
    let is_sorted = series.is_sorted_by_key(|series| series.on_secondary_axis);
    if !is_sorted && series.iter().any(SeriesPlacement::is_deleted_from_legend) {
        return Err(invalid_arg(
            "To delete a series or trendline from the legend, add the series on the secondary axis after the others",
        ));
    }

    check_gaps(chart_type, series)
}

/// Checks the gaps between the bars or columns of a chart. `rust_xlsxwriter`
/// 0.109.0 takes the default gap for none, and keeps the one of an earlier series.
pub(crate) fn check_gaps(chart_type: ChartType, series: &[SeriesPlacement]) -> Result<()> {
    if Group::of(chart_type).is_bar() {
        let (secondary, primary): (Vec<&SeriesPlacement>, Vec<&SeriesPlacement>) =
            series.iter().partition(|series| series.on_secondary_axis);
        let mut written = DEFAULT_GAP;
        for gap in primary
            .iter()
            .chain(&secondary)
            .filter_map(|series| series.gap)
        {
            if gap == DEFAULT_GAP && written != DEFAULT_GAP {
                return Err(invalid_arg(format!(
                    "A chart series can't have the default gap of {DEFAULT_GAP} if another one sets the gap to {written}"
                )));
            }
            written = gap;
        }
    }
    Ok(())
}

/// A series of a chart.
#[napi]
pub struct RuscChartSeries {
    series: ChartSeries,
    pub(crate) placement: SeriesPlacement,
    name: ElementName,
    has_values: bool,
    has_categories: bool,
    /// How many points have a format or custom label.
    formatted_points: usize,
    /// Whether the file has an element for the markers.
    has_marker: bool,
    label_position: Option<LabelPosition>,
    custom_label_positions: Vec<LabelPosition>,
    has_solid_fill: bool,
    is_inverted: bool,
    has_inverted_color: bool,
    trend_type: ChartTrendlineType,
    has_x_error_bars: bool,
    has_y_error_bars: bool,
}

impl RuscChartSeries {
    /// The series, if it is complete and a chart of `chart_type` can have it.
    /// Settings that `rust_xlsxwriter` leaves out for other types, such as the
    /// gap, aren't an error.
    pub(crate) fn checked(&self, chart_type: ChartType) -> Result<&ChartSeries> {
        let group = Group::of(chart_type);
        if !self.has_values {
            return Err(invalid_arg("A chart series needs values: call setValues()"));
        }
        if group == Group::Scatter && !self.has_categories {
            return Err(invalid_arg(
                "A series of a scatter chart needs its X values: call setCategories()",
            ));
        }
        if self.has_marker && !matches!(group, Group::Line | Group::Radar | Group::Scatter) {
            return Err(invalid_arg(format!(
                "The series of {} charts can't have markers",
                group.name()
            )));
        }
        // rust_xlsxwriter leaves this out for scatter charts only.
        if self.is_inverted && !group.is_bar() {
            return Err(invalid_arg(
                "Only the series of bar and column charts can be inverted if negative",
            ));
        }
        if self.has_inverted_color && !self.has_solid_fill {
            return Err(invalid_arg(
                "The color for negative values needs a series with a solid fill: call setFormat()",
            ));
        }
        if self.placement.deleted_from_legend && matches!(group, Group::Pie | Group::Doughnut) {
            return Err(invalid_arg(format!(
                "The legend of {} charts has the points and not the series, which can't be deleted from it",
                group.name()
            )));
        }
        for position in self
            .label_position
            .iter()
            .chain(&self.custom_label_positions)
        {
            group.check_label_position(position)?;
        }
        self.check_trendline(chart_type)?;
        check_error_bars(chart_type, self.has_x_error_bars, self.has_y_error_bars)?;
        self.check_points()?;
        Ok(&self.series)
    }

    fn check_trendline(&self, chart_type: ChartType) -> Result<()> {
        if self.trend_type != ChartTrendlineType::None && !can_have_trendline(chart_type) {
            return Err(invalid_arg(
                "Only the series of area, bar, column, line, stock and scatter charts that aren't stacked can have a trendline",
            ));
        }
        // Excel doesn't show it otherwise ([MS-OI29500] 2.1.1515).
        if let ChartTrendlineType::MovingAverage(period) = self.trend_type
            && let Some(point_count) = self.placement.point_count
            && usize::from(period) >= point_count
        {
            return Err(invalid_arg(format!(
                "The period of a moving average trendline must be less than the number of values of its chart series: it is {period}, and there are {point_count}"
            )));
        }
        Ok(())
    }

    fn replace_points(&mut self, points: &[ChartPoint]) {
        self.series.set_points(points);
        self.formatted_points = points.len();
        self.placement.has_points = !points.is_empty();
    }

    /// Checks that each point with a format or label exists, as
    /// `rust_xlsxwriter` leaves the others out.
    fn check_points(&self) -> Result<()> {
        let count = self.formatted_points.max(self.custom_label_positions.len());
        match self.placement.point_count {
            Some(point_count) if count > point_count => Err(invalid_arg(format!(
                "The chart series has points or custom data labels for {count} points, but its values have {point_count}"
            ))),
            // It takes such values for a single point.
            None if count > 1 => Err(invalid_arg(
                "Only the first point can have a format or custom data label if the values of a chart series are several areas or a table column",
            )),
            _ => Ok(()),
        }
    }
}

impl Default for RuscChartSeries {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartSeries {
    /// Create a series, which needs values
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartSeries {
            series: ChartSeries::new(),
            placement: SeriesPlacement::default(),
            name: ElementName::default(),
            has_values: false,
            has_categories: false,
            formatted_points: 0,
            has_marker: false,
            label_position: None,
            custom_label_positions: Vec::new(),
            has_solid_fill: false,
            is_inverted: false,
            has_inverted_color: false,
            trend_type: ChartTrendlineType::None,
            has_x_error_bars: false,
            has_y_error_bars: false,
        }
    }

    /// Set the range of the values, e.g. `Sheet1!$B$2:$B$7`
    #[napi]
    pub fn set_values(&mut self, range: String) -> Result<&Self> {
        let parsed = parse_data_range("values", &range)?;
        self.series.set_values(&parsed.range);
        self.has_values = true;
        self.placement.point_count = parsed.point_count;
        Ok(self)
    }

    /// Set the range of the categories, or the X values of a scatter chart
    #[napi]
    pub fn set_categories(&mut self, range: String) -> Result<&Self> {
        let parsed = parse_data_range("categories", &range)?;
        self.series.set_categories(&parsed.range);
        self.has_categories = true;
        Ok(self)
    }

    /// Set the name to a text or the cell of a reference such as
    /// `=Sheet1!$A$1`. An empty string removes it.
    #[napi]
    pub fn set_name(&mut self, name: String) -> Result<&Self> {
        let name = self.name.replace("a chart series", &name)?;
        self.series.set_name(&name);
        Ok(self)
    }

    /// Set the fill and line of the series. The series keeps a copy.
    #[napi]
    pub fn set_format(&mut self, format: RuscChartFormatLike) -> Result<&Self> {
        self.series.set_format(&mut to_chart_format(&format)?);
        self.has_solid_fill = has_solid_fill(&format);
        Ok(self)
    }

    /// Set the markers of a line, scatter, radar or stock series. The series
    /// keeps a copy.
    #[napi]
    pub fn set_marker(&mut self, marker: &RuscChartMarker) -> Result<&Self> {
        self.series.set_marker(&marker.checked()?);
        self.has_marker = !matches!(marker.symbol, Some(Symbol::Automatic));
        Ok(self)
    }

    /// Add data labels to all points. The series keeps a copy.
    #[napi]
    pub fn set_data_label(&mut self, data_label: &RuscChartDataLabel) -> Result<&Self> {
        self.series.set_data_label(&data_label.series_label()?);
        self.label_position = Some(data_label.position.clone());
        Ok(self)
    }

    /// Set the data labels of the first points one by one. An empty label stands
    /// for the one of the series. The series keeps copies.
    #[napi]
    pub fn set_custom_data_labels(
        &mut self,
        data_labels: Vec<&RuscChartDataLabel>,
    ) -> Result<&Self> {
        if data_labels.is_empty() {
            return Err(invalid_arg(
                "The custom data labels of a chart series must not be empty",
            ));
        }
        let labels = data_labels
            .iter()
            .map(|label| label.custom_label())
            .collect::<Result<Vec<_>>>()?;
        self.series.set_custom_data_labels(&labels);
        self.custom_label_positions = data_labels
            .iter()
            .map(|label| label.position.clone())
            .collect();
        Ok(self)
    }

    /// Set the formats of the first points one by one. The series keeps copies.
    #[napi]
    pub fn set_points(&mut self, points: Vec<&RuscChartPoint>) -> &Self {
        let points: Vec<_> = points.iter().map(|point| point.point.clone()).collect();
        self.replace_points(&points);
        self
    }

    /// Set the fill colors of the first points: color names, `#RRGGBB` or
    /// `theme:<color>:<shade>`
    #[napi]
    pub fn set_point_colors(&mut self, colors: Vec<String>) -> Result<&Self> {
        let points = colors
            .iter()
            .map(|color| {
                let mut fill = ChartSolidFill::new();
                fill.set_color(parse_color(color)?);
                Ok(ChartPoint::new().set_format(&mut fill))
            })
            .collect::<Result<Vec<_>>>()?;
        self.replace_points(&points);
        Ok(self)
    }

    /// Plot the series on the secondary axis, or on the primary one
    #[napi]
    pub fn set_secondary_axis(&mut self, enable: bool) -> &Self {
        self.series.set_secondary_axis(enable);
        self.placement.on_secondary_axis = enable;
        self
    }

    /// Set the overlap of the bars or columns of a chart in percent, from -100
    /// to 100
    #[napi]
    pub fn set_overlap(&mut self, overlap: f64) -> Result<&Self> {
        let overlap = whole_number("Chart series overlap", overlap, -100.0, 100.0)?;
        self.series.set_overlap(overlap as i8);
        Ok(self)
    }

    /// Set the gap between the groups of bars or columns of a chart, in percent
    /// of their width, from 0 to 500
    #[napi]
    pub fn set_gap(&mut self, gap: f64) -> Result<&Self> {
        let gap = whole_number("Chart series gap", gap, 0.0, 500.0)? as u16;
        self.series.set_gap(gap);
        self.placement.gap = Some(gap);
        Ok(self)
    }

    /// Smooth the line of a line or scatter series, or not
    #[napi]
    pub fn set_smooth(&mut self, enable: bool) -> &Self {
        self.series.set_smooth(enable);
        self
    }

    /// Show negative values of a bar or column series in inverted colors
    #[napi]
    pub fn set_invert_if_negative(&mut self) -> &Self {
        self.series.set_invert_if_negative();
        self.is_inverted = true;
        self
    }

    /// Show negative values of a bar or column series in a color: a color name,
    /// `#RRGGBB` or `theme:<color>:<shade>`. The series needs a solid fill.
    #[napi]
    pub fn set_invert_if_negative_color(&mut self, color: String) -> Result<&Self> {
        self.series
            .set_invert_if_negative_color(parse_color(&color)?);
        self.is_inverted = true;
        self.has_inverted_color = true;
        Ok(self)
    }

    /// Add a trendline. The series keeps a copy.
    #[napi]
    pub fn set_trendline(&mut self, trendline: &RuscChartTrendline) -> Result<&Self> {
        let (copy, trend_type) = trendline.checked()?;
        self.series.set_trendline(copy);
        self.trend_type = trend_type;
        self.placement.trendline = match trend_type {
            ChartTrendlineType::None => TrendlineEntry::None,
            _ if trendline.deleted_from_legend => TrendlineEntry::Deleted,
            _ => TrendlineEntry::Shown,
        };
        Ok(self)
    }

    /// Add horizontal error bars, in a bar or scatter chart. The series keeps a
    /// copy.
    #[napi]
    pub fn set_x_error_bars(&mut self, error_bars: &RuscChartErrorBars) -> &Self {
        self.series.set_x_error_bars(&error_bars.to_error_bars());
        self.has_x_error_bars = true;
        self
    }

    /// Add vertical error bars, in an area, column, line, stock or scatter chart.
    /// The series keeps a copy.
    #[napi]
    pub fn set_y_error_bars(&mut self, error_bars: &RuscChartErrorBars) -> &Self {
        self.series.set_y_error_bars(&error_bars.to_error_bars());
        self.has_y_error_bars = true;
        self
    }

    /// Leave the series out of the legend, or show it again
    #[napi]
    pub fn delete_from_legend(&mut self, enable: bool) -> &Self {
        self.series.delete_from_legend(enable);
        self.placement.deleted_from_legend = enable;
        self
    }
}
