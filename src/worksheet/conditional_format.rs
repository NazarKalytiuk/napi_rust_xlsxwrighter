//! Conditional formats.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{
    ConditionalFormat, ConditionalFormat2ColorScale, ConditionalFormat3ColorScale,
    ConditionalFormatAverage, ConditionalFormatBlank, ConditionalFormatCell,
    ConditionalFormatDataBar, ConditionalFormatDate, ConditionalFormatDuplicate,
    ConditionalFormatError, ConditionalFormatFormula, ConditionalFormatIconSet,
    ConditionalFormatText, ConditionalFormatTop,
};

use super::RuscWorksheet;
use crate::conditional_format::{
    RuscConditionalFormat, parse_average_rule, parse_cell_rule, parse_date_rule, parse_icon_type,
    parse_text_rule, parse_top_rule,
};
use crate::format::RuscFormat;
use crate::utility::range;
use crate::utils::{OrJsError, finite_number, invalid_arg, parse_rgb_color};

#[napi]
impl RuscWorksheet {
    /// Add a conditional format of any type. The worksheet keeps a copy, so the
    /// conditional format can be added again and changed.
    #[napi]
    pub fn add_conditional_format(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        conditional_format: RuscConditionalFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let range = (first_row, first_col, last_row, last_col);
        match conditional_format {
            Either13::A(cell) => self.add_complete_conditional_format(range, &cell.format),
            Either13::B(text) => self.add_complete_conditional_format(range, &text.format),
            Either13::C(top) => self.add_complete_conditional_format(range, &top.format),
            Either13::D(average) => self.add_complete_conditional_format(range, &average.format),
            Either13::E(date) => self.add_complete_conditional_format(range, &date.format),
            Either13::F(formula) => self.add_complete_conditional_format(range, &formula.format),
            Either13::G(blank) => self.add_complete_conditional_format(range, &blank.format),
            Either13::H(error) => self.add_complete_conditional_format(range, &error.format),
            Either13::I(duplicate) => {
                self.add_complete_conditional_format(range, &duplicate.format)
            }
            Either13::J(scale) => self.add_complete_conditional_format(range, &scale.format),
            Either13::K(scale) => self.add_complete_conditional_format(range, &scale.format),
            Either13::L(data_bar) => self.add_complete_conditional_format(range, &data_bar.format),
            Either13::M(icon_set) => {
                self.add_complete_conditional_format(range, &icon_set.build()?)
            }
        }
    }

    /// Add 2-color scale conditional formatting
    #[napi]
    pub fn add_conditional_format_2color_scale(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        min_color: String,
        max_color: String,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormat2ColorScale::new()
            .set_minimum_color(parse_rgb_color("min color", &min_color)?)
            .set_maximum_color(parse_rgb_color("max color", &max_color)?);
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add 2-color scale",
        )
    }

    /// Add 3-color scale conditional formatting
    #[napi]
    // The arguments mirror the positional parameters of the public JS API.
    #[allow(clippy::too_many_arguments)]
    pub fn add_conditional_format_3color_scale(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        min_color: String,
        mid_color: String,
        max_color: String,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormat3ColorScale::new()
            .set_minimum_color(parse_rgb_color("min color", &min_color)?)
            .set_midpoint_color(parse_rgb_color("mid color", &mid_color)?)
            .set_maximum_color(parse_rgb_color("max color", &max_color)?);
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add 3-color scale",
        )
    }

    /// Add data bar conditional formatting
    #[napi]
    pub fn add_conditional_format_data_bar(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        bar_color: String,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatDataBar::new()
            .set_fill_color(parse_rgb_color("bar color", &bar_color)?);
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add data bar",
        )
    }

    /// Add cell-based conditional formatting (greater than, less than, etc.)
    #[napi]
    // The arguments mirror the positional parameters of the public JS API.
    #[allow(clippy::too_many_arguments)]
    pub fn add_conditional_format_cell(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        rule: String,
        value: f64,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatCell::new()
            .set_rule(parse_cell_rule(
                &rule,
                finite_number("The value of a cell rule", value)?,
            )?)
            .set_format(&*format.to_format());
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add cell conditional format",
        )
    }

    /// Add text-based conditional formatting
    #[napi]
    // The arguments mirror the positional parameters of the public JS API.
    #[allow(clippy::too_many_arguments)]
    pub fn add_conditional_format_text(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        rule: String,
        text: String,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatText::new()
            .set_rule(parse_text_rule(&rule, text)?)
            .set_format(&*format.to_format());
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add text conditional format",
        )
    }

    /// Add average/standard deviation conditional formatting
    #[napi]
    pub fn add_conditional_format_average(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        rule: String,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatAverage::new()
            .set_rule(parse_average_rule(&rule)?)
            .set_format(&*format.to_format());
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add average conditional format",
        )
    }

    /// Add top/bottom N conditional formatting
    #[napi]
    // The arguments mirror the positional parameters of the public JS API.
    #[allow(clippy::too_many_arguments)]
    pub fn add_conditional_format_top(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        rule: String,
        value: f64,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatTop::new()
            .set_rule(parse_top_rule(&rule, value)?)
            .set_format(&*format.to_format());
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add top/bottom conditional format",
        )
    }

    /// Add duplicate/unique values conditional formatting
    #[napi]
    pub fn add_conditional_format_duplicate(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        invert: bool,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let mut conditional_format =
            ConditionalFormatDuplicate::new().set_format(&*format.to_format());
        if invert {
            conditional_format = conditional_format.invert();
        }
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add duplicate conditional format",
        )
    }

    /// Add blank/non-blank conditional formatting
    #[napi]
    pub fn add_conditional_format_blank(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        invert: bool,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let mut conditional_format = ConditionalFormatBlank::new().set_format(&*format.to_format());
        if invert {
            conditional_format = conditional_format.invert();
        }
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add blank conditional format",
        )
    }

    /// Add error/non-error conditional formatting
    #[napi]
    pub fn add_conditional_format_error(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        invert: bool,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let mut conditional_format = ConditionalFormatError::new().set_format(&*format.to_format());
        if invert {
            conditional_format = conditional_format.invert();
        }
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add error conditional format",
        )
    }

    /// Add date-based conditional formatting
    #[napi]
    pub fn add_conditional_format_date(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        rule: String,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatDate::new()
            .set_rule(parse_date_rule(&rule)?)
            .set_format(&*format.to_format());
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add date conditional format",
        )
    }

    /// Add formula-based conditional formatting
    #[napi]
    pub fn add_conditional_format_formula(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        formula: String,
        format: &RuscFormat,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format = ConditionalFormatFormula::new()
            .set_rule(&*formula)
            .set_format(&*format.to_format());
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add formula conditional format",
        )
    }

    /// Add icon set conditional formatting
    #[napi]
    pub fn add_conditional_format_icon_set(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        icon_type: String,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        let conditional_format =
            ConditionalFormatIconSet::new().set_icon_type(parse_icon_type(&icon_type)?);
        self.apply_conditional_format(
            (first_row, first_col, last_row, last_col),
            &conditional_format,
            "add icon set conditional format",
        )
    }
}

impl RuscWorksheet {
    /// Adds a conditional format class instance. `rust_xlsxwriter` checks that
    /// it is complete, which makes an incomplete one an invalid argument.
    fn add_complete_conditional_format<T>(
        &self,
        range: (u32, u16, u32, u16),
        conditional_format: &T,
    ) -> Result<()>
    where
        T: ConditionalFormat + Send + Sync,
    {
        conditional_format
            .validate()
            .map_err(|e| invalid_arg(format!("{e}")))?;
        self.apply_conditional_format(range, conditional_format, "add conditional format")
    }

    /// Adds a conditional format to the range (first row, first col, last row,
    /// last col). `action` names the call in errors.
    fn apply_conditional_format<T>(
        &self,
        (first_row, first_col, last_row, last_col): (u32, u16, u32, u16),
        conditional_format: &T,
        action: &str,
    ) -> Result<()>
    where
        T: ConditionalFormat + Send + Sync,
    {
        self.with_worksheet(|ws| {
            ws.add_conditional_format(first_row, first_col, last_row, last_col, conditional_format)
                .or_js_error(action)
        })
    }
}
