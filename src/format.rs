use std::sync::{Arc, OnceLock};

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{
    Color, FontScheme, Format, FormatAlign, FormatBorder, FormatDiagonalBorder, FormatPattern,
    FormatScript, FormatUnderline,
};

use crate::utils::{invalid_arg, parse_border, parse_color_or_default, whole_number};

/// The number format of a cell: a format string or the index of a built-in format.
#[derive(Clone, PartialEq)]
enum NumFormat {
    Custom(String),
    Index(u8),
}

/// A property of the four borders around a cell. A side without a value of its
/// own has the one for all sides.
#[derive(Clone, Copy, Default)]
struct Sides<T> {
    all: Option<T>,
    top: Option<T>,
    bottom: Option<T>,
    left: Option<T>,
    right: Option<T>,
}

impl<T: Copy + Default + PartialEq> Sides<T> {
    /// Fills in the sides that have no value with those of `other`.
    fn merge(self, other: Self) -> Self {
        let all = own_or(&self.all, &other.all, T::default());
        let side = |own: Option<T>, other_side: Option<T>| {
            let value = own_or(&own.or(self.all), &other_side.or(other.all), T::default());
            (value != all).then(|| value.unwrap_or_default())
        };
        Self {
            all,
            top: side(self.top, other.top),
            bottom: side(self.bottom, other.bottom),
            left: side(self.left, other.left),
            right: side(self.right, other.right),
        }
    }
}

/// The value of `own`, or the one of `other` if `own` has none or Excel's
/// default.
fn own_or<T: Clone + PartialEq>(own: &Option<T>, other: &Option<T>, default: T) -> Option<T> {
    [own, other]
        .into_iter()
        .flatten()
        .find(|value| **value != default)
        .cloned()
}

/// Parses a `CellColor` of the JavaScript API.
fn parse_cell_color(color: &str) -> Result<Color> {
    if color.eq_ignore_ascii_case("automatic") {
        return Ok(Color::Automatic);
    }
    parse_color_or_default(color)
}

/// Parses a `CellColor` for the fill of a cell. Excel's automatic fill color is
/// no color, which `rust_xlsxwriter` only takes as the default one.
fn parse_fill_color(color: &str) -> Result<Color> {
    Ok(match parse_cell_color(color)? {
        Color::Automatic => Color::Default,
        color => color,
    })
}

/// The properties set on a format.
#[derive(Clone, Default)]
struct FormatProperties {
    bold: bool,
    italic: bool,
    font_size: Option<f64>,
    font_name: Option<String>,
    font_scheme: Option<FontScheme>,
    font_family: Option<u8>,
    font_charset: Option<u8>,
    font_color: Option<Color>,
    underline: Option<FormatUnderline>,
    strikethrough: bool,
    font_script: Option<FormatScript>,
    background_color: Option<Color>,
    foreground_color: Option<Color>,
    pattern: Option<FormatPattern>,
    align: Option<FormatAlign>,
    vertical_align: Option<FormatAlign>,
    text_wrap: bool,
    indent: Option<u8>,
    rotation: Option<i16>,
    shrink: bool,
    reading_direction: Option<u8>,
    borders: Sides<FormatBorder>,
    border_colors: Sides<Color>,
    border_diagonal: Option<FormatBorder>,
    border_diagonal_color: Option<Color>,
    border_diagonal_type: Option<FormatDiagonalBorder>,
    num_format: Option<NumFormat>,
    unlocked: bool,
    hidden: bool,
    quote_prefix: bool,
    hyperlink: bool,
    checkbox: bool,
}

#[napi]
#[derive(Clone)]
pub struct RuscFormat {
    /// Changed only through `properties_mut`, which keeps `built` up to date.
    properties: FormatProperties,
    /// The `rust_xlsxwriter` format of `properties`, built on first use. One
    /// format is usually written to many cells.
    built: OnceLock<Arc<Format>>,
}

impl Default for RuscFormat {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscFormat {
    /// Create a new format
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscFormat {
            properties: FormatProperties::default(),
            built: OnceLock::new(),
        }
    }

    /// Set bold text
    #[napi]
    pub fn set_bold(&mut self) -> Result<()> {
        self.properties_mut().bold = true;
        Ok(())
    }

    /// Turn bold text off
    #[napi]
    pub fn unset_bold(&mut self) -> Result<()> {
        self.properties_mut().bold = false;
        Ok(())
    }

    /// Set italic text
    #[napi]
    pub fn set_italic(&mut self) -> Result<()> {
        self.properties_mut().italic = true;
        Ok(())
    }

    /// Turn italic text off
    #[napi]
    pub fn unset_italic(&mut self) -> Result<()> {
        self.properties_mut().italic = false;
        Ok(())
    }

    /// Set font size
    #[napi]
    pub fn set_font_size(&mut self, size: f64) -> Result<()> {
        self.properties_mut().font_size = Some(size);
        Ok(())
    }

    /// Set font color
    #[napi]
    pub fn set_font_color(&mut self, color: String) -> Result<()> {
        self.properties_mut().font_color = Some(parse_cell_color(&color)?);
        Ok(())
    }

    /// Set background color
    #[napi]
    pub fn set_background_color(&mut self, color: String) -> Result<()> {
        self.properties_mut().background_color = Some(parse_fill_color(&color)?);
        Ok(())
    }

    /// Set horizontal alignment
    #[napi]
    pub fn set_align(&mut self, align: String) -> Result<()> {
        self.properties_mut().align = Some(match align.as_str() {
            "general" => FormatAlign::General,
            "left" => FormatAlign::Left,
            "center" => FormatAlign::Center,
            "right" => FormatAlign::Right,
            "fill" => FormatAlign::Fill,
            "justify" => FormatAlign::Justify,
            "centerAcross" => FormatAlign::CenterAcross,
            "distributed" => FormatAlign::Distributed,
            _ => return Err(invalid_arg(format!("Invalid alignment: {align}"))),
        });
        Ok(())
    }

    /// Set vertical alignment
    #[napi]
    pub fn set_vertical_align(&mut self, align: String) -> Result<()> {
        self.properties_mut().vertical_align = Some(match align.as_str() {
            "general" => FormatAlign::General,
            "top" => FormatAlign::Top,
            "center" => FormatAlign::VerticalCenter,
            "bottom" => FormatAlign::Bottom,
            "justify" => FormatAlign::VerticalJustify,
            "distributed" => FormatAlign::VerticalDistributed,
            _ => {
                return Err(invalid_arg(format!("Invalid vertical alignment: {align}")));
            }
        });
        Ok(())
    }

    /// Set border style
    #[napi]
    pub fn set_border(&mut self, border: String) -> Result<()> {
        self.properties_mut().borders.all = Some(parse_border(&border)?);
        Ok(())
    }

    /// Set number format
    #[napi]
    pub fn set_num_format(&mut self, num_format: String) -> Result<()> {
        self.properties_mut().num_format = Some(NumFormat::Custom(num_format));
        Ok(())
    }

    /// Set one of Excel's built-in number formats by its index
    #[napi]
    pub fn set_num_format_index(&mut self, index: f64) -> Result<()> {
        // The indices between have no format that is the same in every language.
        let built_in = index.fract() == 0.0
            && ((0.0..=22.0).contains(&index) || (37.0..=49.0).contains(&index));
        if !built_in {
            return Err(invalid_arg(format!(
                "The number format index must be a whole number from 0 to 22 or from 37 to 49, got {index}"
            )));
        }
        self.properties_mut().num_format = Some(NumFormat::Index(index as u8));
        Ok(())
    }

    /// Set font name (e.g., 'Arial', 'Calibri', 'Times New Roman')
    #[napi]
    pub fn set_font_name(&mut self, font_name: String) -> Result<()> {
        self.properties_mut().font_name = Some(font_name);
        Ok(())
    }

    /// Set whether the font uses a body, headings, or custom font scheme.
    #[napi]
    pub fn set_font_scheme(&mut self, scheme: String) -> Result<()> {
        self.properties_mut().font_scheme = Some(match scheme.as_str() {
            "body" => FontScheme::Body,
            "headings" => FontScheme::Headings,
            "none" => FontScheme::None,
            _ => {
                return Err(Error::new(
                    Status::InvalidArg,
                    format!(
                        "Invalid font scheme: {}. Valid values: 'body', 'headings', 'none'",
                        scheme
                    ),
                ));
            }
        });
        Ok(())
    }

    /// Set the font family number (0-14)
    #[napi]
    pub fn set_font_family(&mut self, family: f64) -> Result<()> {
        let family = whole_number("The font family", family, 0.0, 14.0)?;
        self.properties_mut().font_family = Some(family as u8);
        Ok(())
    }

    /// Set the font character set (0-255)
    #[napi]
    pub fn set_font_charset(&mut self, charset: f64) -> Result<()> {
        let charset = whole_number("The font character set", charset, 0.0, 255.0)?;
        self.properties_mut().font_charset = Some(charset as u8);
        Ok(())
    }

    /// Set text underline style
    #[napi]
    pub fn set_underline(&mut self, underline: String) -> Result<()> {
        self.properties_mut().underline = Some(match underline.as_str() {
            "none" => FormatUnderline::None,
            "single" => FormatUnderline::Single,
            "double" => FormatUnderline::Double,
            "singleAccounting" => FormatUnderline::SingleAccounting,
            "doubleAccounting" => FormatUnderline::DoubleAccounting,
            _ => {
                return Err(invalid_arg(format!(
                    "Invalid underline style: {underline}. Valid values: 'none', 'single', 'double', 'singleAccounting', 'doubleAccounting'"
                )));
            }
        });
        Ok(())
    }

    /// Set strikethrough text
    #[napi]
    pub fn set_strikethrough(&mut self) -> Result<()> {
        self.properties_mut().strikethrough = true;
        Ok(())
    }

    /// Turn strikethrough text off
    #[napi]
    pub fn unset_strikethrough(&mut self) -> Result<()> {
        self.properties_mut().strikethrough = false;
        Ok(())
    }

    /// Set foreground color (for patterns)
    #[napi]
    pub fn set_foreground_color(&mut self, color: String) -> Result<()> {
        self.properties_mut().foreground_color = Some(parse_fill_color(&color)?);
        Ok(())
    }

    /// Set fill pattern
    #[napi]
    pub fn set_pattern(&mut self, pattern: String) -> Result<()> {
        let pattern_enum = match pattern.as_str() {
            "none" => FormatPattern::None,
            "solid" => FormatPattern::Solid,
            "mediumGray" => FormatPattern::MediumGray,
            "darkGray" => FormatPattern::DarkGray,
            "lightGray" => FormatPattern::LightGray,
            "darkHorizontal" => FormatPattern::DarkHorizontal,
            "darkVertical" => FormatPattern::DarkVertical,
            "darkDown" => FormatPattern::DarkDown,
            "darkUp" => FormatPattern::DarkUp,
            "darkGrid" => FormatPattern::DarkGrid,
            "darkTrellis" => FormatPattern::DarkTrellis,
            "lightHorizontal" => FormatPattern::LightHorizontal,
            "lightVertical" => FormatPattern::LightVertical,
            "lightDown" => FormatPattern::LightDown,
            "lightUp" => FormatPattern::LightUp,
            "lightGrid" => FormatPattern::LightGrid,
            "lightTrellis" => FormatPattern::LightTrellis,
            "gray125" => FormatPattern::Gray125,
            "gray0625" => FormatPattern::Gray0625,
            _ => {
                return Err(Error::new(
                    Status::InvalidArg,
                    format!("Invalid pattern: {}", pattern),
                ));
            }
        };
        self.properties_mut().pattern = Some(pattern_enum);
        Ok(())
    }

    /// Enable text wrapping in the cell
    #[napi]
    pub fn set_text_wrap(&mut self) -> Result<()> {
        self.properties_mut().text_wrap = true;
        Ok(())
    }

    /// Turn text wrapping off
    #[napi]
    pub fn unset_text_wrap(&mut self) -> Result<()> {
        self.properties_mut().text_wrap = false;
        Ok(())
    }

    /// Set text indentation level (0-15)
    #[napi]
    pub fn set_indent(&mut self, indent: u32) -> Result<()> {
        if indent > 15 {
            return Err(Error::new(
                Status::InvalidArg,
                "Indent level must be between 0 and 15".to_string(),
            ));
        }
        self.properties_mut().indent = Some(indent as u8);
        Ok(())
    }

    /// Set text rotation in degrees (-90 to 90, or 270 for vertical text)
    #[napi]
    pub fn set_rotation(&mut self, rotation: i32) -> Result<()> {
        if !(-90..=90).contains(&rotation) && rotation != 270 {
            return Err(Error::new(
                Status::InvalidArg,
                "Rotation must be between -90 and 90, or 270 for vertical text".to_string(),
            ));
        }
        self.properties_mut().rotation = Some(rotation as i16);
        Ok(())
    }

    /// Shrink text to fit cell
    #[napi]
    pub fn set_shrink(&mut self) -> Result<()> {
        self.properties_mut().shrink = true;
        Ok(())
    }

    /// Turn shrinking of text off
    #[napi]
    pub fn unset_shrink(&mut self) -> Result<()> {
        self.properties_mut().shrink = false;
        Ok(())
    }

    /// Set top border style
    #[napi]
    pub fn set_border_top(&mut self, border: String) -> Result<()> {
        self.properties_mut().borders.top = Some(parse_border(&border)?);
        Ok(())
    }

    /// Set bottom border style
    #[napi]
    pub fn set_border_bottom(&mut self, border: String) -> Result<()> {
        self.properties_mut().borders.bottom = Some(parse_border(&border)?);
        Ok(())
    }

    /// Set left border style
    #[napi]
    pub fn set_border_left(&mut self, border: String) -> Result<()> {
        self.properties_mut().borders.left = Some(parse_border(&border)?);
        Ok(())
    }

    /// Set right border style
    #[napi]
    pub fn set_border_right(&mut self, border: String) -> Result<()> {
        self.properties_mut().borders.right = Some(parse_border(&border)?);
        Ok(())
    }

    /// Set color for all borders
    #[napi]
    pub fn set_border_color(&mut self, color: String) -> Result<()> {
        self.properties_mut().border_colors.all = Some(parse_cell_color(&color)?);
        Ok(())
    }

    /// Set top border color
    #[napi]
    pub fn set_border_top_color(&mut self, color: String) -> Result<()> {
        self.properties_mut().border_colors.top = Some(parse_cell_color(&color)?);
        Ok(())
    }

    /// Set bottom border color
    #[napi]
    pub fn set_border_bottom_color(&mut self, color: String) -> Result<()> {
        self.properties_mut().border_colors.bottom = Some(parse_cell_color(&color)?);
        Ok(())
    }

    /// Set left border color
    #[napi]
    pub fn set_border_left_color(&mut self, color: String) -> Result<()> {
        self.properties_mut().border_colors.left = Some(parse_cell_color(&color)?);
        Ok(())
    }

    /// Set right border color
    #[napi]
    pub fn set_border_right_color(&mut self, color: String) -> Result<()> {
        self.properties_mut().border_colors.right = Some(parse_cell_color(&color)?);
        Ok(())
    }

    /// Unlock cell (for use with worksheet protection)
    #[napi]
    pub fn set_unlocked(&mut self) -> Result<()> {
        self.properties_mut().unlocked = true;
        Ok(())
    }

    /// Lock cell (cell will be protected when worksheet is protected)
    #[napi]
    pub fn set_locked(&mut self) -> Result<()> {
        self.properties_mut().unlocked = false;
        Ok(())
    }

    /// Hide formulas in cell (for use with worksheet protection)
    #[napi]
    pub fn set_hidden(&mut self) -> Result<()> {
        self.properties_mut().hidden = true;
        Ok(())
    }

    /// Show formulas in cell again
    #[napi]
    pub fn unset_hidden(&mut self) -> Result<()> {
        self.properties_mut().hidden = false;
        Ok(())
    }

    /// Set font script (superscript or subscript)
    #[napi]
    pub fn set_font_script(&mut self, script: String) -> Result<()> {
        self.properties_mut().font_script = Some(match script.to_lowercase().as_str() {
            "none" => FormatScript::None,
            "superscript" => FormatScript::Superscript,
            "subscript" => FormatScript::Subscript,
            _ => {
                return Err(Error::new(
                    Status::InvalidArg,
                    format!(
                        "Invalid font script: {}. Use 'superscript', 'subscript' or 'none'",
                        script
                    ),
                ));
            }
        });
        Ok(())
    }

    /// Set diagonal border style
    #[napi]
    pub fn set_border_diagonal(&mut self, border: String) -> Result<()> {
        self.properties_mut().border_diagonal = Some(parse_border(&border)?);
        Ok(())
    }

    /// Set diagonal border color
    #[napi]
    pub fn set_border_diagonal_color(&mut self, color: String) -> Result<()> {
        self.properties_mut().border_diagonal_color = Some(parse_cell_color(&color)?);
        Ok(())
    }

    /// Set diagonal border type (up, down, or both)
    #[napi]
    pub fn set_border_diagonal_type(&mut self, border_type: String) -> Result<()> {
        self.properties_mut().border_diagonal_type =
            Some(match border_type.to_lowercase().as_str() {
                "none" => FormatDiagonalBorder::None,
                "up" => FormatDiagonalBorder::BorderUp,
                "down" => FormatDiagonalBorder::BorderDown,
                "both" | "updown" => FormatDiagonalBorder::BorderUpDown,
                _ => {
                    return Err(Error::new(
                        Status::InvalidArg,
                        format!(
                            "Invalid diagonal border type: {}. Use 'up', 'down', 'both' or 'none'",
                            border_type
                        ),
                    ));
                }
            });
        Ok(())
    }

    /// Set reading direction (0=context, 1=left-to-right, 2=right-to-left)
    #[napi]
    pub fn set_reading_direction(&mut self, direction: u8) -> Result<()> {
        if direction > 2 {
            return Err(Error::new(
                Status::InvalidArg,
                "Reading direction must be 0 (context), 1 (LTR), or 2 (RTL)".to_string(),
            ));
        }
        self.properties_mut().reading_direction = Some(direction);
        Ok(())
    }

    /// Set quote prefix (force string interpretation with leading apostrophe)
    #[napi]
    pub fn set_quote_prefix(&mut self) -> Result<()> {
        self.properties_mut().quote_prefix = true;
        Ok(())
    }

    /// Turn the quote prefix off
    #[napi]
    pub fn unset_quote_prefix(&mut self) -> Result<()> {
        self.properties_mut().quote_prefix = false;
        Ok(())
    }

    /// Show the boolean value of the cell as a checkbox
    #[napi]
    pub fn set_checkbox(&mut self) -> Result<()> {
        self.properties_mut().checkbox = true;
        Ok(())
    }

    /// Show the boolean value of the cell as text
    #[napi]
    pub fn unset_checkbox(&mut self) -> Result<()> {
        self.properties_mut().checkbox = false;
        Ok(())
    }

    /// Use the "Hyperlink" cell style, with its color and underline
    #[napi]
    pub fn set_hyperlink(&mut self) -> Result<()> {
        let properties = self.properties_mut();
        properties.hyperlink = true;
        // The style brings the link color, which can't be set on its own.
        properties.font_color = None;
        properties.underline = Some(FormatUnderline::Single);
        properties.font_scheme = Some(FontScheme::None);
        Ok(())
    }

    /// Stop using the "Hyperlink" cell style and its color, but keep the underline
    #[napi]
    pub fn unset_hyperlink_style(&mut self) -> Result<()> {
        self.properties_mut().hyperlink = false;
        Ok(())
    }

    /// Create a format with the properties of this one and, where it has none,
    /// those of `other`
    #[napi]
    pub fn merge(&self, other: &RuscFormat) -> RuscFormat {
        RuscFormat {
            properties: self.properties.merge(&other.properties),
            built: OnceLock::new(),
        }
    }

    /// Whether the format sets a number format of its own.
    pub(crate) fn has_num_format(&self) -> bool {
        self.properties.num_format.is_some()
    }

    /// The `rust_xlsxwriter` format, shared by all writes until a property
    /// changes. A caller's copy stays valid when that happens.
    pub(crate) fn to_format(&self) -> Arc<Format> {
        Arc::clone(self.built.get_or_init(|| Arc::new(self.properties.build())))
    }

    /// The properties for a setter to change; discards the built format.
    fn properties_mut(&mut self) -> &mut FormatProperties {
        self.built.take();
        &mut self.properties
    }
}

impl FormatProperties {
    /// Fills in the properties that aren't set, or have Excel's default, with
    /// those of `other`. What is turned on in either one stays on.
    fn merge(&self, other: &Self) -> Self {
        Self {
            bold: self.bold || other.bold,
            italic: self.italic || other.italic,
            font_size: own_or(&self.font_size, &other.font_size, 11.0),
            font_name: own_or(&self.font_name, &other.font_name, "Calibri".to_string()),
            font_scheme: own_or(
                &self.used_font_scheme(),
                &other.used_font_scheme(),
                FontScheme::Body,
            ),
            font_family: own_or(&self.font_family, &other.font_family, 2),
            font_charset: own_or(&self.font_charset, &other.font_charset, 0),
            font_color: if self.hyperlink && self.font_color.is_none() {
                None
            } else {
                own_or(&self.font_color, &other.font_color, Color::Default)
            },
            underline: own_or(&self.underline, &other.underline, FormatUnderline::None),
            strikethrough: self.strikethrough || other.strikethrough,
            font_script: own_or(&self.font_script, &other.font_script, FormatScript::None),
            background_color: own_or(
                &self.background_color,
                &other.background_color,
                Color::Default,
            ),
            foreground_color: own_or(
                &self.foreground_color,
                &other.foreground_color,
                Color::Default,
            ),
            pattern: own_or(&self.pattern, &other.pattern, FormatPattern::None),
            align: own_or(&self.align, &other.align, FormatAlign::General),
            vertical_align: own_or(
                &self.vertical_align,
                &other.vertical_align,
                FormatAlign::General,
            ),
            text_wrap: self.text_wrap || other.text_wrap,
            indent: own_or(&self.indent, &other.indent, 0),
            rotation: own_or(&self.rotation, &other.rotation, 0),
            shrink: self.shrink || other.shrink,
            reading_direction: own_or(&self.reading_direction, &other.reading_direction, 0),
            borders: self.borders.merge(other.borders),
            border_colors: self.border_colors.merge(other.border_colors),
            border_diagonal: own_or(
                &self.border_diagonal,
                &other.border_diagonal,
                FormatBorder::None,
            ),
            border_diagonal_color: own_or(
                &self.border_diagonal_color,
                &other.border_diagonal_color,
                Color::Default,
            ),
            border_diagonal_type: own_or(
                &self.border_diagonal_type,
                &other.border_diagonal_type,
                FormatDiagonalBorder::None,
            ),
            num_format: own_or(&self.num_format, &other.num_format, NumFormat::Index(0)),
            unlocked: self.unlocked || other.unlocked,
            hidden: self.hidden || other.hidden,
            quote_prefix: self.quote_prefix || other.quote_prefix,
            hyperlink: self.hyperlink,
            checkbox: self.checkbox || other.checkbox,
        }
    }

    /// The font scheme. A font set by name doesn't belong to the theme unless
    /// a scheme is set as well.
    fn used_font_scheme(&self) -> Option<FontScheme> {
        self.font_scheme
            .or(self.font_name.as_ref().map(|_| FontScheme::None))
    }

    /// Builds the `rust_xlsxwriter` format with these properties.
    fn build(&self) -> Format {
        let mut fmt = Format::new();

        // The style comes with a color, an underline and a font scheme, which
        // the properties below can change.
        if self.hyperlink {
            fmt = fmt.set_hyperlink();
        }

        // Font properties
        if self.bold {
            fmt = fmt.set_bold();
        }

        if self.italic {
            fmt = fmt.set_italic();
        }

        if self.strikethrough {
            fmt = fmt.set_font_strikethrough();
        }

        if let Some(size) = self.font_size {
            fmt = fmt.set_font_size(size);
        }

        if let Some(ref name) = self.font_name {
            fmt = fmt.set_font_name(name);
        }

        if let Some(scheme) = self.font_scheme {
            fmt = fmt.set_font_scheme(scheme);
        }

        if let Some(family) = self.font_family {
            fmt = fmt.set_font_family(family);
        }

        if let Some(charset) = self.font_charset {
            fmt = fmt.set_font_charset(charset);
        }

        if let Some(color) = self.font_color {
            fmt = fmt.set_font_color(color);
        }

        if let Some(underline) = self.underline {
            fmt = fmt.set_underline(underline);
        }

        // Fill/background properties
        if let Some(color) = self.background_color {
            fmt = fmt.set_background_color(color);
        }

        if let Some(color) = self.foreground_color {
            fmt = fmt.set_foreground_color(color);
        }

        if let Some(pattern) = self.pattern {
            fmt = fmt.set_pattern(pattern);
        }

        // Alignment properties
        // A new format has the general alignment in both directions.
        for align in [self.align, self.vertical_align]
            .into_iter()
            .flatten()
            .filter(|align| *align != FormatAlign::General)
        {
            fmt = fmt.set_align(align);
        }

        if self.text_wrap {
            fmt = fmt.set_text_wrap();
        }

        if let Some(indent) = self.indent {
            fmt = fmt.set_indent(indent);
        }

        if let Some(rotation) = self.rotation {
            fmt = fmt.set_rotation(rotation);
        }

        if self.shrink {
            fmt = fmt.set_shrink();
        }

        // Border properties
        if let Some(border) = self.borders.all {
            fmt = fmt.set_border(border);
        }

        if let Some(border) = self.borders.top {
            fmt = fmt.set_border_top(border);
        }

        if let Some(border) = self.borders.bottom {
            fmt = fmt.set_border_bottom(border);
        }

        if let Some(border) = self.borders.left {
            fmt = fmt.set_border_left(border);
        }

        if let Some(border) = self.borders.right {
            fmt = fmt.set_border_right(border);
        }

        if let Some(color) = self.border_colors.all {
            fmt = fmt.set_border_color(color);
        }

        if let Some(color) = self.border_colors.top {
            fmt = fmt.set_border_top_color(color);
        }

        if let Some(color) = self.border_colors.bottom {
            fmt = fmt.set_border_bottom_color(color);
        }

        if let Some(color) = self.border_colors.left {
            fmt = fmt.set_border_left_color(color);
        }

        if let Some(color) = self.border_colors.right {
            fmt = fmt.set_border_right_color(color);
        }

        // Number format
        match &self.num_format {
            Some(NumFormat::Custom(num_format)) => fmt = fmt.set_num_format(num_format),
            Some(NumFormat::Index(index)) => fmt = fmt.set_num_format_index(*index),
            None => {}
        }

        // Protection
        if self.unlocked {
            fmt = fmt.set_unlocked();
        }

        if self.hidden {
            fmt = fmt.set_hidden();
        }

        // Font script (superscript/subscript)
        if let Some(script) = self.font_script {
            fmt = fmt.set_font_script(script);
        }

        // Diagonal borders
        if let Some(border) = self.border_diagonal {
            fmt = fmt.set_border_diagonal(border);
        }

        if let Some(color) = self.border_diagonal_color {
            fmt = fmt.set_border_diagonal_color(color);
        }

        if let Some(border_type) = self.border_diagonal_type {
            fmt = fmt.set_border_diagonal_type(border_type);
        }

        // Reading direction
        if let Some(direction) = self.reading_direction {
            fmt = fmt.set_reading_direction(direction);
        }

        // Quote prefix
        if self.quote_prefix {
            fmt = fmt.set_quote_prefix();
        }

        // Checkbox
        if self.checkbox {
            fmt = fmt.set_checkbox();
        }

        fmt
    }
}
