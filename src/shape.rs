// Shape module for Excel shapes (textboxes) and their formatting
use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{
    Shape, ShapeFont, ShapeFormat, ShapeGradientFill, ShapeGradientStop, ShapeLine,
    ShapePatternFill, ShapeSolidFill, ShapeText, ShapeTextDirection, ShapeTextHorizontalAlignment,
    ShapeTextVerticalAlignment,
};

use crate::drawing::{
    check_font_size, check_gradient_stops, check_line_width, parse_character_set, parse_dash_type,
    parse_gradient_angle, parse_gradient_stop, parse_gradient_type, parse_pattern,
    parse_pitch_family, parse_transparency,
};
use crate::sheet_range::parse_cell_link;
use crate::url::{RuscUrlData, has_external_fragment, to_object_url};
use crate::utils::{invalid_arg, object_height, object_width, parse_color, parse_object_movement};

#[napi]
pub struct RuscShape {
    pub(crate) shape: Shape,
    has_url: bool,
}

#[napi]
impl RuscShape {
    /// Create a new textbox shape
    #[napi(factory)]
    pub fn textbox() -> Self {
        RuscShape {
            shape: Shape::textbox(),
            has_url: false,
        }
    }

    /// Set the text content of the textbox
    #[napi]
    pub fn set_text(&mut self, text: String) -> &Self {
        self.shape = self.shape.clone().set_text(&text);
        self
    }

    /// Show the text of a cell, such as `=Sheet1!$A$1`, in the textbox
    #[napi]
    pub fn set_text_link(&mut self, cell: String) -> Result<&Self> {
        let cell = parse_cell_link(&cell)
            .map_err(|reason| invalid_arg(format!("Invalid text link: {cell}. {reason}")))?;
        self.shape = self.shape.clone().set_text_link(cell.as_str());
        Ok(self)
    }

    /// Add a link to the shape, with an optional tip but without a text
    #[napi]
    pub fn set_url(&mut self, url: Either<String, RuscUrlData>) -> Result<&Self> {
        let url = RuscUrlData::from(url);
        // `rust_xlsxwriter` would leave the part out.
        if has_external_fragment(&url.url) {
            return Err(invalid_arg(
                "The link of a shape can't have a '#' part, except for an 'internal:' link",
            ));
        }
        let url = to_object_url("a shape", url)?;
        self.shape = self
            .shape
            .clone()
            .set_url(url)
            .map_err(|e| invalid_arg(format!("Failed to set URL: {e}")))?;
        self.has_url = true;
        Ok(self)
    }

    /// Set the width in pixels
    #[napi]
    pub fn set_width(&mut self, width: f64) -> Result<&Self> {
        let width = object_width("The width of a shape", width, 5.0)?;
        self.shape = self.shape.clone().set_width(width);
        Ok(self)
    }

    /// Set the height in pixels
    #[napi]
    pub fn set_height(&mut self, height: f64) -> Result<&Self> {
        let height = object_height("The height of a shape", height, 5.0)?;
        self.shape = self.shape.clone().set_height(height);
        Ok(self)
    }

    /// Set the alt text for accessibility
    #[napi]
    pub fn set_alt_text(&mut self, alt_text: String) -> &Self {
        self.shape = self.shape.clone().set_alt_text(&alt_text);
        self
    }

    /// Set how the shape moves and sizes with cells
    #[napi]
    pub fn set_object_movement(&mut self, option: String) -> Result<&Self> {
        let movement = parse_object_movement(&option)?;
        self.shape = self.shape.clone().set_object_movement(movement);
        Ok(self)
    }

    /// Set the fill and line of the shape. The shape keeps a copy, so later
    /// changes to `format` don't affect it.
    #[napi]
    pub fn set_format(&mut self, format: &RuscShapeFormat) -> &Self {
        self.shape = self.shape.clone().set_format(&format.format);
        self
    }

    /// Set the font of the shape text. The shape keeps a copy.
    #[napi]
    pub fn set_font(&mut self, font: &RuscShapeFont) -> &Self {
        self.shape = self.shape.clone().set_font(&font.font);
        self
    }

    /// Set the alignment and direction of the shape text. The shape keeps a
    /// copy.
    #[napi]
    pub fn set_text_options(&mut self, options: &RuscShapeText) -> &Self {
        self.shape = self.shape.clone().set_text_options(&options.text);
        self
    }

    /// Get the internal shape reference
    pub(crate) fn get_shape(&self) -> &Shape {
        &self.shape
    }

    pub(crate) fn has_url(&self) -> bool {
        self.has_url
    }
}

/// The fill and line of a shape.
#[napi]
pub struct RuscShapeFormat {
    format: ShapeFormat,
}

impl Default for RuscShapeFormat {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscShapeFormat {
    /// Create a shape format with Excel's default fill and line
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscShapeFormat {
            format: ShapeFormat::new(),
        }
    }

    /// Fill the shape with a solid color. The format keeps a copy.
    #[napi]
    pub fn set_solid_fill(&mut self, fill: &RuscShapeSolidFill) -> &Self {
        self.format = self.format.clone().set_solid_fill(&fill.fill);
        self
    }

    /// Fill the shape with a pattern. The format keeps a copy.
    #[napi]
    pub fn set_pattern_fill(&mut self, fill: &RuscShapePatternFill) -> &Self {
        self.format = self.format.clone().set_pattern_fill(&fill.fill);
        self
    }

    /// Fill the shape with a gradient. The format keeps a copy.
    #[napi]
    pub fn set_gradient_fill(&mut self, fill: &RuscShapeGradientFill) -> Result<&Self> {
        self.format = self.format.clone().set_gradient_fill(fill.checked()?);
        Ok(self)
    }

    /// Give the shape no fill, so the cells behind it show through
    #[napi]
    pub fn set_no_fill(&mut self) -> &Self {
        self.format = self.format.clone().set_no_fill();
        self
    }

    /// Set the border line of the shape. The format keeps a copy.
    #[napi]
    pub fn set_line(&mut self, line: &RuscShapeLine) -> &Self {
        self.format = self.format.clone().set_line(&line.line);
        self
    }

    /// Give the shape no border line
    #[napi]
    pub fn set_no_line(&mut self) -> &Self {
        self.format = self.format.clone().set_no_line();
        self
    }
}

/// The border line of a shape.
#[napi]
pub struct RuscShapeLine {
    line: ShapeLine,
}

impl Default for RuscShapeLine {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscShapeLine {
    /// Create a shape line: a solid 0.75 pt line in the theme color
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscShapeLine {
            line: ShapeLine::new(),
        }
    }

    /// Set the line color: a color name, `#RRGGBB` or `theme:<color>:<shade>`
    #[napi]
    pub fn set_color(&mut self, color: String) -> Result<&Self> {
        self.line = self.line.clone().set_color(parse_color(&color)?);
        Ok(self)
    }

    /// Set the line width in points, from 0 to 1584. Excel rounds it to the
    /// nearest quarter point.
    #[napi]
    pub fn set_width(&mut self, width: f64) -> Result<&Self> {
        let width = check_line_width("Shape line width", width)?;
        self.line = self.line.clone().set_width(width);
        Ok(self)
    }

    /// Set the dash style of the line
    #[napi]
    pub fn set_dash_type(&mut self, dash_type: String) -> Result<&Self> {
        self.line = self
            .line
            .clone()
            .set_dash_type(parse_dash_type("shape line dash type", &dash_type)?);
        Ok(self)
    }

    /// Set the line transparency in percent, from 0 (opaque) to 100
    #[napi]
    pub fn set_transparency(&mut self, transparency: f64) -> Result<&Self> {
        self.line = self
            .line
            .clone()
            .set_transparency(parse_transparency(transparency)?);
        Ok(self)
    }

    /// Hide the line, or show it again
    #[napi]
    pub fn set_hidden(&mut self, hidden: bool) -> &Self {
        self.line = self.line.clone().set_hidden(hidden);
        self
    }
}

/// A solid fill of a shape.
#[napi]
pub struct RuscShapeSolidFill {
    fill: ShapeSolidFill,
}

impl Default for RuscShapeSolidFill {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscShapeSolidFill {
    /// Create a solid fill in the theme color
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscShapeSolidFill {
            fill: ShapeSolidFill::new(),
        }
    }

    /// Set the fill color: a color name, `#RRGGBB` or `theme:<color>:<shade>`
    #[napi]
    pub fn set_color(&mut self, color: String) -> Result<&Self> {
        self.fill = self.fill.clone().set_color(parse_color(&color)?);
        Ok(self)
    }

    /// Set the fill transparency in percent, from 0 (opaque) to 100
    #[napi]
    pub fn set_transparency(&mut self, transparency: f64) -> Result<&Self> {
        self.fill = self
            .fill
            .clone()
            .set_transparency(parse_transparency(transparency)?);
        Ok(self)
    }
}

/// A pattern fill of a shape.
#[napi]
pub struct RuscShapePatternFill {
    fill: ShapePatternFill,
}

impl Default for RuscShapePatternFill {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscShapePatternFill {
    /// Create a pattern fill: `dotted5Percent` in the theme colors
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscShapePatternFill {
            fill: ShapePatternFill::new(),
        }
    }

    /// Set the pattern
    #[napi]
    pub fn set_pattern(&mut self, pattern: String) -> Result<&Self> {
        let pattern = parse_pattern("shape pattern fill type", &pattern)?;
        self.fill = self.fill.clone().set_pattern(pattern);
        Ok(self)
    }

    /// Set the color of the pattern: a color name, `#RRGGBB` or
    /// `theme:<color>:<shade>`
    #[napi]
    pub fn set_foreground_color(&mut self, color: String) -> Result<&Self> {
        self.fill = self.fill.clone().set_foreground_color(parse_color(&color)?);
        Ok(self)
    }

    /// Set the color behind the pattern: a color name, `#RRGGBB` or
    /// `theme:<color>:<shade>`
    #[napi]
    pub fn set_background_color(&mut self, color: String) -> Result<&Self> {
        self.fill = self.fill.clone().set_background_color(parse_color(&color)?);
        Ok(self)
    }
}

/// A color at one position of a shape gradient.
#[napi]
pub struct RuscShapeGradientStop {
    stop: ShapeGradientStop,
}

#[napi]
impl RuscShapeGradientStop {
    /// Create a gradient stop from a color (a color name, `#RRGGBB` or
    /// `theme:<color>:<shade>`) and its position in percent, from 0 to 100
    #[napi(constructor)]
    pub fn new(color: String, position: f64) -> Result<Self> {
        let (color, position) = parse_gradient_stop(&color, position)?;
        Ok(RuscShapeGradientStop {
            stop: ShapeGradientStop::new(color, position),
        })
    }
}

/// A gradient fill of a shape.
#[napi]
pub struct RuscShapeGradientFill {
    fill: ShapeGradientFill,
    has_stops: bool,
}

impl RuscShapeGradientFill {
    /// The fill, if it has stops: DrawingML has no gradient without them, but
    /// `rust_xlsxwriter` would write one.
    fn checked(&self) -> Result<&ShapeGradientFill> {
        if !self.has_stops {
            return Err(invalid_arg(
                "A shape gradient fill needs stops: call setGradientStops()",
            ));
        }
        Ok(&self.fill)
    }
}

impl Default for RuscShapeGradientFill {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscShapeGradientFill {
    /// Create a linear gradient fill at 90 degrees, from top to bottom
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscShapeGradientFill {
            fill: ShapeGradientFill::new(),
            has_stops: false,
        }
    }

    /// Set the shape of the gradient: 'linear', 'radial', 'rectangular' or
    /// 'path'
    #[napi]
    pub fn set_type(&mut self, gradient_type: String) -> Result<&Self> {
        let gradient_type = parse_gradient_type("shape gradient fill type", &gradient_type)?;
        self.fill = self.fill.clone().set_type(gradient_type);
        Ok(self)
    }

    /// Set the 2 to 10 colors of the gradient. The fill keeps a copy.
    #[napi]
    pub fn set_gradient_stops(&mut self, stops: Vec<&RuscShapeGradientStop>) -> Result<&Self> {
        check_gradient_stops(stops.len())?;
        let stops: Vec<_> = stops.iter().map(|stop| stop.stop.clone()).collect();
        self.fill = self.fill.clone().set_gradient_stops(&stops);
        self.has_stops = true;
        Ok(self)
    }

    /// Set the angle of a linear gradient in degrees, from 0 to 359
    #[napi]
    pub fn set_angle(&mut self, angle: f64) -> Result<&Self> {
        self.fill = self.fill.clone().set_angle(parse_gradient_angle(angle)?);
        Ok(self)
    }
}

/// The font of shape text.
#[napi]
pub struct RuscShapeFont {
    font: ShapeFont,
}

impl Default for RuscShapeFont {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscShapeFont {
    /// Create a shape font: the theme font at 11 pt
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscShapeFont {
            font: ShapeFont::new(),
        }
    }

    /// Set the font name, e.g. "Arial"
    #[napi]
    pub fn set_name(&mut self, name: String) -> &Self {
        self.font = self.font.clone().set_name(name);
        self
    }

    /// Set the font size in points, from 1 to 4000
    #[napi]
    pub fn set_size(&mut self, size: f64) -> Result<&Self> {
        let size = check_font_size("Shape font size", size)?;
        self.font = self.font.clone().set_size(size);
        Ok(self)
    }

    /// Make the text bold
    #[napi]
    pub fn set_bold(&mut self) -> &Self {
        self.font = self.font.clone().set_bold();
        self
    }

    /// Make the text not bold
    #[napi]
    pub fn unset_bold(&mut self) -> &Self {
        self.font = self.font.clone().unset_bold();
        self
    }

    /// Make the text italic
    #[napi]
    pub fn set_italic(&mut self) -> &Self {
        self.font = self.font.clone().set_italic();
        self
    }

    /// Underline the text with a single line
    #[napi]
    pub fn set_underline(&mut self) -> &Self {
        self.font = self.font.clone().set_underline();
        self
    }

    /// Strike through the text with a single line
    #[napi]
    pub fn set_strikethrough(&mut self) -> &Self {
        self.font = self.font.clone().set_strikethrough();
        self
    }

    /// Set the text color: a color name, `#RRGGBB` or `theme:<color>:<shade>`
    #[napi]
    pub fn set_color(&mut self, color: String) -> Result<&Self> {
        self.font = self.font.clone().set_color(parse_color(&color)?);
        Ok(self)
    }

    /// Set the pitch and family of the font, for programs that don't have it:
    /// the pitch (0 to 2) plus the family (0 to 5) times 16
    #[napi]
    pub fn set_pitch_family(&mut self, family: f64) -> Result<&Self> {
        let family = parse_pitch_family("Shape font pitch family", family)?;
        self.font = self.font.clone().set_pitch_family(family);
        Ok(self)
    }

    /// Set the character set of the font, from 0 to 127
    #[napi]
    pub fn set_character_set(&mut self, character_set: f64) -> Result<&Self> {
        let character_set = parse_character_set("Shape font character set", character_set)?;
        self.font = self.font.clone().set_character_set(character_set);
        Ok(self)
    }
}

/// The alignment and direction of shape text.
#[napi]
pub struct RuscShapeText {
    text: ShapeText,
}

impl Default for RuscShapeText {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscShapeText {
    /// Create text options: horizontal text at the top, default alignment
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscShapeText {
            text: ShapeText::new(),
        }
    }

    /// Set the horizontal alignment of the text
    #[napi]
    pub fn set_horizontal_alignment(&mut self, alignment: String) -> Result<&Self> {
        let alignment = match alignment.as_str() {
            "default" => ShapeTextHorizontalAlignment::Default,
            "left" => ShapeTextHorizontalAlignment::Left,
            "center" => ShapeTextHorizontalAlignment::Center,
            "right" => ShapeTextHorizontalAlignment::Right,
            _ => {
                return Err(Error::new(
                    Status::InvalidArg,
                    format!(
                        "Invalid shape text horizontal alignment: {alignment}. Use 'default', 'left', 'center' or 'right'"
                    ),
                ));
            }
        };
        self.text = self.text.clone().set_horizontal_alignment(alignment);
        Ok(self)
    }

    /// Set the vertical alignment of the text
    #[napi]
    pub fn set_vertical_alignment(&mut self, alignment: String) -> Result<&Self> {
        let alignment = match alignment.as_str() {
            "top" => ShapeTextVerticalAlignment::Top,
            "middle" => ShapeTextVerticalAlignment::Middle,
            "bottom" => ShapeTextVerticalAlignment::Bottom,
            "topCentered" => ShapeTextVerticalAlignment::TopCentered,
            "middleCentered" => ShapeTextVerticalAlignment::MiddleCentered,
            "bottomCentered" => ShapeTextVerticalAlignment::BottomCentered,
            _ => {
                return Err(Error::new(
                    Status::InvalidArg,
                    format!(
                        "Invalid shape text vertical alignment: {alignment}. Use 'top', 'middle', 'bottom', 'topCentered', 'middleCentered' or 'bottomCentered'"
                    ),
                ));
            }
        };
        self.text = self.text.clone().set_vertical_alignment(alignment);
        Ok(self)
    }

    /// Set the direction of the text
    #[napi]
    pub fn set_direction(&mut self, direction: String) -> Result<&Self> {
        let direction = match direction.as_str() {
            "horizontal" => ShapeTextDirection::Horizontal,
            "rotate90" => ShapeTextDirection::Rotate90,
            "rotate270" => ShapeTextDirection::Rotate270,
            "stacked" => ShapeTextDirection::Stacked,
            "rotate90EastAsian" => ShapeTextDirection::Rotate90EastAsian,
            _ => {
                return Err(Error::new(
                    Status::InvalidArg,
                    format!(
                        "Invalid shape text direction: {direction}. Use 'horizontal', 'rotate90', 'rotate270', 'stacked' or 'rotate90EastAsian'"
                    ),
                ));
            }
        };
        self.text = self.text.clone().set_direction(direction);
        Ok(self)
    }
}
