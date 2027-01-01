//! The formatting options that shapes and charts share.
//!
//! `rust_xlsxwriter` has two sets of types for them, such as `ShapeLine` and
//! `ChartLine`, with the same variants and limits. It ignores a value outside
//! the limits, at most with a warning on stderr, so the values are checked here.
//!
//! The first argument of a function, `name`, names the value in errors.

use napi::bindgen_prelude::*;
use rust_xlsxwriter::{
    ChartGradientFillType, ChartLineDashType, ChartPatternFillType, Color, ShapeGradientFillType,
    ShapeLineDashType, ShapePatternFillType,
};

use crate::utils::{invalid_arg, parse_color, whole_number};

/// An enum whose variants have names in the JavaScript API.
pub trait FromName: Sized {
    fn from_name(name: &str) -> Option<Self>;
}

/// Gives the variants of one or several enums names, the same for each enum.
macro_rules! impl_from_name {
    ([$($enum:ty),+], $variants:tt) => {
        $(impl_from_name!(@one $enum, $variants);)+
    };
    (@one $enum:ty, { $($name:literal => $variant:ident,)+ }) => {
        impl $crate::drawing::FromName for $enum {
            fn from_name(name: &str) -> Option<Self> {
                match name {
                    $($name => Some(Self::$variant),)+
                    _ => None,
                }
            }
        }
    };
}

pub(crate) use impl_from_name;

impl_from_name!([ShapeLineDashType, ChartLineDashType], {
    "solid" => Solid,
    "roundDot" => RoundDot,
    "squareDot" => SquareDot,
    "dash" => Dash,
    "dashDot" => DashDot,
    "longDash" => LongDash,
    "longDashDot" => LongDashDot,
    "longDashDotDot" => LongDashDotDot,
});

impl_from_name!([ShapePatternFillType, ChartPatternFillType], {
    "dotted5Percent" => Dotted5Percent,
    "dotted10Percent" => Dotted10Percent,
    "dotted20Percent" => Dotted20Percent,
    "dotted25Percent" => Dotted25Percent,
    "dotted30Percent" => Dotted30Percent,
    "dotted40Percent" => Dotted40Percent,
    "dotted50Percent" => Dotted50Percent,
    "dotted60Percent" => Dotted60Percent,
    "dotted70Percent" => Dotted70Percent,
    "dotted75Percent" => Dotted75Percent,
    "dotted80Percent" => Dotted80Percent,
    "dotted90Percent" => Dotted90Percent,
    "diagonalStripesLightDownwards" => DiagonalStripesLightDownwards,
    "diagonalStripesLightUpwards" => DiagonalStripesLightUpwards,
    "diagonalStripesDarkDownwards" => DiagonalStripesDarkDownwards,
    "diagonalStripesDarkUpwards" => DiagonalStripesDarkUpwards,
    "diagonalStripesWideDownwards" => DiagonalStripesWideDownwards,
    "diagonalStripesWideUpwards" => DiagonalStripesWideUpwards,
    "verticalStripesLight" => VerticalStripesLight,
    "horizontalStripesLight" => HorizontalStripesLight,
    "verticalStripesNarrow" => VerticalStripesNarrow,
    "horizontalStripesNarrow" => HorizontalStripesNarrow,
    "verticalStripesDark" => VerticalStripesDark,
    "horizontalStripesDark" => HorizontalStripesDark,
    "stripesBackslashes" => StripesBackslashes,
    "stripesForwardSlashes" => StripesForwardSlashes,
    "horizontalStripesAlternating" => HorizontalStripesAlternating,
    "verticalStripesAlternating" => VerticalStripesAlternating,
    "smallConfetti" => SmallConfetti,
    "largeConfetti" => LargeConfetti,
    "zigzag" => Zigzag,
    "wave" => Wave,
    "diagonalBrick" => DiagonalBrick,
    "horizontalBrick" => HorizontalBrick,
    "weave" => Weave,
    "plaid" => Plaid,
    "divot" => Divot,
    "dottedGrid" => DottedGrid,
    "dottedDiamond" => DottedDiamond,
    "shingle" => Shingle,
    "trellis" => Trellis,
    "sphere" => Sphere,
    "smallGrid" => SmallGrid,
    "largeGrid" => LargeGrid,
    "smallCheckerboard" => SmallCheckerboard,
    "largeCheckerboard" => LargeCheckerboard,
    "outlinedDiamondGrid" => OutlinedDiamondGrid,
    "solidDiamondGrid" => SolidDiamondGrid,
});

impl_from_name!([ShapeGradientFillType, ChartGradientFillType], {
    "linear" => Linear,
    "radial" => Radial,
    "rectangular" => Rectangular,
    "path" => Path,
});

pub fn parse_dash_type<T: FromName>(name: &str, dash_type: &str) -> Result<T> {
    T::from_name(dash_type).ok_or_else(|| {
        invalid_arg(format!(
            "Invalid {name}: {dash_type}. Use 'solid', 'roundDot', 'squareDot', 'dash', 'dashDot', 'longDash', 'longDashDot' or 'longDashDotDot'"
        ))
    })
}

pub fn parse_pattern<T: FromName>(name: &str, pattern: &str) -> Result<T> {
    T::from_name(pattern).ok_or_else(|| invalid_arg(format!("Invalid {name}: {pattern}")))
}

pub fn parse_gradient_type<T: FromName>(name: &str, gradient_type: &str) -> Result<T> {
    T::from_name(gradient_type).ok_or_else(|| {
        invalid_arg(format!(
            "Invalid {name}: {gradient_type}. Use 'linear', 'radial', 'rectangular' or 'path'"
        ))
    })
}

/// Parses the color and the position, in percent, of a gradient stop.
pub fn parse_gradient_stop(color: &str, position: f64) -> Result<(Color, u8)> {
    let position = whole_number("The position of a gradient stop", position, 0.0, 100.0)?;
    Ok((parse_color(color)?, position as u8))
}

/// Checks how many stops a gradient has. Excel takes 2 to 10.
pub fn check_gradient_stops(count: usize) -> Result<()> {
    if (2..=10).contains(&count) {
        return Ok(());
    }
    Err(invalid_arg(format!(
        "A gradient fill must have 2 to 10 stops, got {count}"
    )))
}

pub fn parse_gradient_angle(angle: f64) -> Result<u16> {
    Ok(whole_number("The angle of a gradient", angle, 0.0, 359.0)? as u16)
}

pub fn parse_transparency(transparency: f64) -> Result<u8> {
    if transparency.fract() != 0.0 || !(0.0..=100.0).contains(&transparency) {
        return Err(invalid_arg(format!(
            "Transparency must be an integer from 0 to 100, got {transparency}"
        )));
    }
    Ok(transparency as u8)
}

/// Checks a line width in points.
pub fn check_line_width(name: &str, width: f64) -> Result<f64> {
    if (0.0..=1584.0).contains(&width) {
        return Ok(width);
    }
    Err(invalid_arg(format!(
        "{name} must be between 0 and 1584 points, got {width}"
    )))
}

/// Checks a font size in points. DrawingML allows 100 to 400000 hundredths of a
/// point; `rust_xlsxwriter` rounds the size to a whole number of them.
pub fn check_font_size(name: &str, size: f64) -> Result<f64> {
    if (1.0..=4000.0).contains(&size) {
        return Ok(size);
    }
    Err(invalid_arg(format!(
        "{name} must be between 1 and 4000 points, got {size}"
    )))
}

/// Parses a pitch and family: one of the values that DrawingML lists.
pub fn parse_pitch_family(name: &str, family: f64) -> Result<u8> {
    let family = whole_number(name, family, 0.0, 255.0)? as u8;
    if family % 16 > 2 || family / 16 > 5 {
        return Err(invalid_arg(format!(
            "{name} must be a pitch from 0 to 2 plus 16 times a family from 0 to 5, got {family}"
        )));
    }
    Ok(family)
}

/// Parses a character set. DrawingML stores those above 127 as negative numbers,
/// but `rust_xlsxwriter` would write them unchanged.
pub fn parse_character_set(name: &str, character_set: f64) -> Result<u8> {
    Ok(whole_number(name, character_set, 0.0, 127.0)? as u8)
}
