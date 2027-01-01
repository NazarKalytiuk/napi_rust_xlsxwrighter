//! The formats, fonts and layouts of chart elements: value classes that are
//! copied when they are passed on. See `chart.rs` for how charts are built up.
//!
//! Where a value is only complete once every setter was called, such as the
//! stops of a gradient, it is checked when it is passed on: use the methods
//! that return a `Result` instead of the fields.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{
    ChartFont, ChartFormat, ChartGradientFill, ChartGradientStop, ChartLayout, ChartLine,
    ChartPatternFill, ChartSolidFill,
};

use crate::drawing::{
    check_font_size, check_gradient_stops, check_line_width, parse_dash_type, parse_gradient_angle,
    parse_gradient_stop, parse_gradient_type, parse_pattern, parse_transparency,
};
use crate::utils::{invalid_arg, parse_color, whole_number};

/// What the `setFormat()` methods of chart elements take: a format, or one
/// line or fill as the whole format.
#[napi]
pub type RuscChartFormatLike<'a> = Either5<
    &'a RuscChartFormat,
    &'a RuscChartLine,
    &'a RuscChartSolidFill,
    &'a RuscChartPatternFill,
    &'a RuscChartGradientFill,
>;

/// Copies the argument of a `setFormat()` method.
pub(crate) fn to_chart_format(format: &RuscChartFormatLike) -> Result<ChartFormat> {
    let mut copy = ChartFormat::new();
    match format {
        Either5::A(format) => return Ok(format.to_format()),
        Either5::B(line) => copy.set_line(line.checked()?),
        Either5::C(fill) => copy.set_solid_fill(&fill.fill),
        Either5::D(fill) => copy.set_pattern_fill(&fill.fill),
        Either5::E(fill) => copy.set_gradient_fill(fill.checked()?),
    };
    Ok(copy)
}

/// The format of an element that is only a line. Excel drops a fill there
/// ([MS-OI29500] 2.1.1555). `elements` names them in errors, e.g. `"Drop lines"`.
pub(crate) fn to_line_format(elements: &str, format: &RuscChartFormatLike) -> Result<ChartFormat> {
    let has_fill = match format {
        Either5::A(format) => !matches!(format.fill, None | Some(Fill::None)),
        Either5::B(_) => false,
        Either5::C(_) | Either5::D(_) | Either5::E(_) => true,
    };
    if has_fill {
        return Err(invalid_arg(format!(
            "{elements} can't have a fill: use a ChartLine"
        )));
    }
    to_chart_format(format)
}

/// Whether the argument of a `setFormat()` method has a solid fill.
pub(crate) fn has_solid_fill(format: &RuscChartFormatLike) -> bool {
    match format {
        Either5::A(format) => matches!(format.fill, Some(Fill::Solid(_))),
        Either5::C(_) => true,
        _ => false,
    }
}

/// The fill of a [`RuscChartFormat`].
enum Fill {
    None,
    Solid(ChartSolidFill),
    Pattern(ChartPatternFill),
    Gradient(ChartGradientFill),
}

/// The line of a [`RuscChartFormat`].
enum Line {
    None,
    Visible(ChartLine),
}

/// The fill and line of a chart element.
///
/// A `ChartFormat` keeps every fill it was given and writes the one that comes
/// first in a fixed order, so the last one is kept here instead.
#[napi]
pub struct RuscChartFormat {
    fill: Option<Fill>,
    line: Option<Line>,
}

impl RuscChartFormat {
    fn to_format(&self) -> ChartFormat {
        let mut format = ChartFormat::new();
        match &self.fill {
            Some(Fill::None) => format.set_no_fill(),
            Some(Fill::Solid(fill)) => format.set_solid_fill(fill),
            Some(Fill::Pattern(fill)) => format.set_pattern_fill(fill),
            Some(Fill::Gradient(fill)) => format.set_gradient_fill(fill),
            None => &mut format,
        };
        match &self.line {
            Some(Line::None) => format.set_no_line(),
            Some(Line::Visible(line)) => format.set_line(line),
            None => &mut format,
        };
        format
    }
}

impl Default for RuscChartFormat {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartFormat {
    /// Create a chart format with Excel's default fill and line
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartFormat {
            fill: None,
            line: None,
        }
    }

    /// Fill the element with a solid color. The format keeps a copy.
    #[napi]
    pub fn set_solid_fill(&mut self, fill: &RuscChartSolidFill) -> &Self {
        self.fill = Some(Fill::Solid(fill.fill.clone()));
        self
    }

    /// Fill the element with a pattern. The format keeps a copy.
    #[napi]
    pub fn set_pattern_fill(&mut self, fill: &RuscChartPatternFill) -> &Self {
        self.fill = Some(Fill::Pattern(fill.fill.clone()));
        self
    }

    /// Fill the element with a gradient, which needs its stops. The format
    /// keeps a copy.
    #[napi]
    pub fn set_gradient_fill(&mut self, fill: &RuscChartGradientFill) -> Result<&Self> {
        self.fill = Some(Fill::Gradient(fill.checked()?.clone()));
        Ok(self)
    }

    /// Give the element no fill
    #[napi]
    pub fn set_no_fill(&mut self) -> &Self {
        self.fill = Some(Fill::None);
        self
    }

    /// Set the line of the element. The format keeps a copy.
    #[napi]
    pub fn set_line(&mut self, line: &RuscChartLine) -> Result<&Self> {
        self.line = Some(Line::Visible(line.checked()?.clone()));
        Ok(self)
    }

    /// Set the border of the element, the same as `setLine()`
    #[napi]
    pub fn set_border(&mut self, line: &RuscChartLine) -> Result<&Self> {
        self.set_line(line)
    }

    /// Give the element no line
    #[napi]
    pub fn set_no_line(&mut self) -> &Self {
        self.line = Some(Line::None);
        self
    }

    /// Give the element no border, the same as `setNoLine()`
    #[napi]
    pub fn set_no_border(&mut self) -> &Self {
        self.set_no_line()
    }
}

/// The line or border of a chart element.
#[napi]
pub struct RuscChartLine {
    line: ChartLine,
    has_color: bool,
    is_transparent: bool,
}

impl RuscChartLine {
    /// The line, if all of its settings have an effect: `rust_xlsxwriter`
    /// writes the transparency of a line only with a color.
    pub(crate) fn checked(&self) -> Result<&ChartLine> {
        if self.is_transparent && !self.has_color {
            return Err(invalid_arg(
                "A chart line with a transparency needs a color: call setColor()",
            ));
        }
        Ok(&self.line)
    }
}

impl Default for RuscChartLine {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartLine {
    /// Create a chart line: a solid line in the color and width that Excel
    /// gives the element
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartLine {
            line: ChartLine::new(),
            has_color: false,
            is_transparent: false,
        }
    }

    /// Set the line color: a color name, `#RRGGBB` or `theme:<color>:<shade>`
    #[napi]
    pub fn set_color(&mut self, color: String) -> Result<&Self> {
        self.line.set_color(parse_color(&color)?);
        self.has_color = true;
        Ok(self)
    }

    /// Set the line width in points, from 0 to 1584. Excel rounds it to the
    /// nearest quarter point.
    #[napi]
    pub fn set_width(&mut self, width: f64) -> Result<&Self> {
        self.line
            .set_width(check_line_width("Chart line width", width)?);
        Ok(self)
    }

    /// Set the dash style of the line
    #[napi]
    pub fn set_dash_type(&mut self, dash_type: String) -> Result<&Self> {
        self.line
            .set_dash_type(parse_dash_type("chart line dash type", &dash_type)?);
        Ok(self)
    }

    /// Set the line transparency in percent, from 0 (opaque) to 100. The line
    /// needs a color as well.
    #[napi]
    pub fn set_transparency(&mut self, transparency: f64) -> Result<&Self> {
        let transparency = parse_transparency(transparency)?;
        self.line.set_transparency(transparency);
        self.is_transparent = transparency > 0;
        Ok(self)
    }

    /// Hide the line, or show it again
    #[napi]
    pub fn set_hidden(&mut self, hidden: bool) -> &Self {
        self.line.set_hidden(hidden);
        self
    }
}

/// A solid fill of a chart element.
#[napi]
pub struct RuscChartSolidFill {
    fill: ChartSolidFill,
}

impl Default for RuscChartSolidFill {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartSolidFill {
    /// Create a black solid fill
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartSolidFill {
            fill: ChartSolidFill::new(),
        }
    }

    /// Set the fill color: a color name, `#RRGGBB` or `theme:<color>:<shade>`
    #[napi]
    pub fn set_color(&mut self, color: String) -> Result<&Self> {
        self.fill.set_color(parse_color(&color)?);
        Ok(self)
    }

    /// Set the fill transparency in percent, from 0 (opaque) to 100
    #[napi]
    pub fn set_transparency(&mut self, transparency: f64) -> Result<&Self> {
        self.fill
            .set_transparency(parse_transparency(transparency)?);
        Ok(self)
    }
}

/// A pattern fill of a chart element.
#[napi]
pub struct RuscChartPatternFill {
    fill: ChartPatternFill,
}

impl Default for RuscChartPatternFill {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartPatternFill {
    /// Create a pattern fill: `dotted5Percent` in Excel's default colors
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartPatternFill {
            fill: ChartPatternFill::new(),
        }
    }

    /// Set the pattern
    #[napi]
    pub fn set_pattern(&mut self, pattern: String) -> Result<&Self> {
        self.fill
            .set_pattern(parse_pattern("chart pattern fill type", &pattern)?);
        Ok(self)
    }

    /// Set the color of the pattern: a color name, `#RRGGBB` or
    /// `theme:<color>:<shade>`
    #[napi]
    pub fn set_foreground_color(&mut self, color: String) -> Result<&Self> {
        self.fill.set_foreground_color(parse_color(&color)?);
        Ok(self)
    }

    /// Set the color behind the pattern: a color name, `#RRGGBB` or
    /// `theme:<color>:<shade>`
    #[napi]
    pub fn set_background_color(&mut self, color: String) -> Result<&Self> {
        self.fill.set_background_color(parse_color(&color)?);
        Ok(self)
    }
}

/// A color at a position of a gradient.
#[napi]
pub struct RuscChartGradientStop {
    stop: ChartGradientStop,
}

#[napi]
impl RuscChartGradientStop {
    /// Create a gradient stop from a color (a color name, `#RRGGBB` or
    /// `theme:<color>:<shade>`) and its position in percent, from 0 to 100
    #[napi(constructor)]
    pub fn new(color: String, position: f64) -> Result<Self> {
        let (color, position) = parse_gradient_stop(&color, position)?;
        Ok(RuscChartGradientStop {
            stop: ChartGradientStop::new(color, position),
        })
    }
}

/// A gradient fill of a chart element.
#[napi]
pub struct RuscChartGradientFill {
    fill: ChartGradientFill,
    has_stops: bool,
}

impl RuscChartGradientFill {
    /// The fill, if it has stops: DrawingML has no gradient without them, but
    /// `rust_xlsxwriter` would write one.
    fn checked(&self) -> Result<&ChartGradientFill> {
        if !self.has_stops {
            return Err(invalid_arg(
                "A chart gradient fill needs stops: call setGradientStops()",
            ));
        }
        Ok(&self.fill)
    }
}

impl Default for RuscChartGradientFill {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartGradientFill {
    /// Create a linear gradient fill at 90 degrees, from top to bottom
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartGradientFill {
            fill: ChartGradientFill::new(),
            has_stops: false,
        }
    }

    /// Set the shape of the gradient: 'linear', 'radial', 'rectangular' or
    /// 'path'
    #[napi]
    pub fn set_type(&mut self, gradient_type: String) -> Result<&Self> {
        self.fill.set_type(parse_gradient_type(
            "chart gradient fill type",
            &gradient_type,
        )?);
        Ok(self)
    }

    /// Set the 2 to 10 colors of the gradient. The fill keeps a copy.
    #[napi]
    pub fn set_gradient_stops(&mut self, stops: Vec<&RuscChartGradientStop>) -> Result<&Self> {
        check_gradient_stops(stops.len())?;
        let stops: Vec<_> = stops.iter().map(|stop| stop.stop.clone()).collect();
        self.fill.set_gradient_stops(&stops);
        self.has_stops = true;
        Ok(self)
    }

    /// Set the angle of a linear gradient in degrees, from 0 to 359
    #[napi]
    pub fn set_angle(&mut self, angle: f64) -> Result<&Self> {
        self.fill.set_angle(parse_gradient_angle(angle)?);
        Ok(self)
    }
}

/// The font of a chart element.
#[napi]
pub struct RuscChartFont {
    pub(crate) font: ChartFont,
    pub(crate) has_color: bool,
}

impl Default for RuscChartFont {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartFont {
    /// Create a chart font with Excel's defaults for the element
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartFont {
            font: ChartFont::new(),
            has_color: false,
        }
    }

    /// Set the font name, e.g. "Arial"
    #[napi]
    pub fn set_name(&mut self, name: String) -> &Self {
        self.font.set_name(name);
        self
    }

    /// Set the font size in points, from 1 to 4000
    #[napi]
    pub fn set_size(&mut self, size: f64) -> Result<&Self> {
        self.font
            .set_size(check_font_size("Chart font size", size)?);
        Ok(self)
    }

    /// Make the text bold
    #[napi]
    pub fn set_bold(&mut self) -> &Self {
        self.font.set_bold();
        self
    }

    /// Make the text not bold, for elements that are bold by default
    #[napi]
    pub fn unset_bold(&mut self) -> &Self {
        self.font.unset_bold();
        self
    }

    /// Make the text italic
    #[napi]
    pub fn set_italic(&mut self) -> &Self {
        self.font.set_italic();
        self
    }

    /// Underline the text with a single line
    #[napi]
    pub fn set_underline(&mut self) -> &Self {
        self.font.set_underline();
        self
    }

    /// Strike through the text with a single line
    #[napi]
    pub fn set_strikethrough(&mut self) -> &Self {
        self.font.set_strikethrough();
        self
    }

    /// Set the text color: a color name, `#RRGGBB` or `theme:<color>:<shade>`
    #[napi]
    pub fn set_color(&mut self, color: String) -> Result<&Self> {
        self.font.set_color(parse_color(&color)?);
        self.has_color = true;
        Ok(self)
    }

    /// Set the rotation of the text in degrees, from -90 to 90, or 270 for
    /// stacked and 271 for stacked East Asian text
    #[napi]
    pub fn set_rotation(&mut self, rotation: f64) -> Result<&Self> {
        if rotation.fract() != 0.0
            || !((-90.0..=90.0).contains(&rotation) || (270.0..=271.0).contains(&rotation))
        {
            return Err(invalid_arg(format!(
                "Chart font rotation must be an integer from -90 to 90, 270 (stacked) or 271 (stacked East Asian), got {rotation}"
            )));
        }
        self.font.set_rotation(rotation as i16);
        Ok(self)
    }

    /// Show the text from right to left, or from left to right
    #[napi]
    pub fn set_right_to_left(&mut self, enable: bool) -> &Self {
        self.font.set_right_to_left(enable);
        self
    }

    /// Set the pitch and family of the font, for programs that don't have it:
    /// the pitch (0 to 2) plus the family (0 to 5) times 16
    #[napi]
    pub fn set_pitch_family(&mut self, family: f64) -> Result<&Self> {
        // The values that DrawingML lists.
        let family = whole_number("Chart font pitch family", family, 0.0, 255.0)? as u8;
        if family % 16 > 2 || family / 16 > 5 {
            return Err(invalid_arg(format!(
                "Chart font pitch family must be a pitch from 0 to 2 plus 16 times a family from 0 to 5, got {family}"
            )));
        }
        self.font.set_pitch_family(family);
        Ok(self)
    }

    /// Set the character set of the font, from 0 to 127
    #[napi]
    pub fn set_character_set(&mut self, character_set: f64) -> Result<&Self> {
        // DrawingML stores the larger ones as negative numbers, but
        // rust_xlsxwriter would write them unchanged.
        let character_set = whole_number("Chart font character set", character_set, 0.0, 127.0)?;
        self.font.set_character_set(character_set as u8);
        Ok(self)
    }
}

/// The position and size of a chart element, relative to the chart.
#[napi]
pub struct RuscChartLayout {
    pub(crate) layout: ChartLayout,
    has_dimensions: bool,
}

impl RuscChartLayout {
    /// The layout for an element whose size follows from its text, for which
    /// `rust_xlsxwriter` ignores the dimensions. `element` names it in errors,
    /// e.g. `"a chart title"`.
    pub(crate) fn position_only(&self, element: &str) -> Result<&ChartLayout> {
        if self.has_dimensions {
            return Err(invalid_arg(format!(
                "The size of {element} can't be set: use a layout without setDimensions()"
            )));
        }
        Ok(&self.layout)
    }
}

impl Default for RuscChartLayout {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscChartLayout {
    /// Create an empty layout, with which Excel places the element itself
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscChartLayout {
            layout: ChartLayout::new(),
            has_dimensions: false,
        }
    }

    /// Set the distance from the left and top edge of the chart, as fractions
    /// of its width and height from 0 to 1
    #[napi]
    pub fn set_offset(&mut self, x_offset: f64, y_offset: f64) -> Result<&Self> {
        for (name, offset) in [("x", x_offset), ("y", y_offset)] {
            if !(0.0..=1.0).contains(&offset) {
                return Err(invalid_arg(format!(
                    "The {name} offset of a chart layout must be from 0 to 1, got {offset}"
                )));
            }
        }
        self.layout = self.layout.clone().set_offset(x_offset, y_offset);
        Ok(self)
    }

    /// Set the width and height, as fractions of those of the chart, above 0
    /// and up to 1
    #[napi]
    pub fn set_dimensions(&mut self, width: f64, height: f64) -> Result<&Self> {
        for (name, size) in [("width", width), ("height", height)] {
            if !(size > 0.0 && size <= 1.0) {
                return Err(invalid_arg(format!(
                    "The {name} of a chart layout must be above 0 and up to 1, got {size}"
                )));
            }
        }
        self.layout = self.layout.clone().set_dimensions(width, height);
        self.has_dimensions = true;
        Ok(self)
    }
}
