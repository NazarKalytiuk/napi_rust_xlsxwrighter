use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{
    DataValidation, DataValidationErrorStyle, DataValidationRule, Formula, IntoDataValidationValue,
};

use crate::datetime::{datetime_from_js, time_from_js};
use crate::utils::{
    check_formula, invalid_arg, parse_multi_range, parse_validation_rule, whole_number,
};

#[napi]
pub struct RuscDataValidation {
    pub(crate) validation: DataValidation,
}

impl Default for RuscDataValidation {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscDataValidation {
    /// Create a new data validation with "any value" type
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscDataValidation {
            validation: DataValidation::new(),
        }
    }

    /// Allow whole number validation
    #[napi]
    pub fn allow_whole_number(&mut self, rule: String, value: i32) -> Result<()> {
        let rule_enum = parse_validation_rule(&rule, value)?;
        self.validation = self.validation.clone().allow_whole_number(rule_enum);
        Ok(())
    }

    /// Allow whole number validation between two values
    #[napi]
    pub fn allow_whole_number_between(&mut self, min: i32, max: i32) -> Result<()> {
        self.validation = self
            .validation
            .clone()
            .allow_whole_number(DataValidationRule::Between(min, max));
        Ok(())
    }

    /// Allow whole numbers that are not between two values
    #[napi]
    pub fn allow_whole_number_not_between(&mut self, min: f64, max: f64) -> Result<()> {
        let rule = DataValidationRule::NotBetween(
            whole_value("The minimum", min)?,
            whole_value("The maximum", max)?,
        );
        self.validation = self.validation.clone().allow_whole_number(rule);
        Ok(())
    }

    /// Allow whole numbers that match a rule against a formula. The rules 'between'
    /// and 'notBetween' have a second formula, the maximum.
    #[napi]
    pub fn allow_whole_number_formula(
        &mut self,
        rule: String,
        formula: String,
        maximum: Option<String>,
    ) -> Result<()> {
        let rule = parse_formula_rule(&rule, formula, maximum)?;
        self.validation = self.validation.clone().allow_whole_number_formula(rule);
        Ok(())
    }

    /// Allow decimal number validation
    #[napi]
    pub fn allow_decimal_number(&mut self, rule: String, value: f64) -> Result<()> {
        let rule_enum = parse_validation_rule(&rule, value)?;
        self.validation = self.validation.clone().allow_decimal_number(rule_enum);
        Ok(())
    }

    /// Allow decimal number validation between two values
    #[napi]
    pub fn allow_decimal_number_between(&mut self, min: f64, max: f64) -> Result<()> {
        self.validation = self
            .validation
            .clone()
            .allow_decimal_number(DataValidationRule::Between(min, max));
        Ok(())
    }

    /// Allow decimal numbers that are not between two values
    #[napi]
    pub fn allow_decimal_number_not_between(&mut self, min: f64, max: f64) -> Result<()> {
        let rule = DataValidationRule::NotBetween(
            finite_value("The minimum", min)?,
            finite_value("The maximum", max)?,
        );
        self.validation = self.validation.clone().allow_decimal_number(rule);
        Ok(())
    }

    /// Allow decimal numbers that match a rule against a formula. The rules
    /// 'between' and 'notBetween' have a second formula, the maximum.
    #[napi]
    pub fn allow_decimal_number_formula(
        &mut self,
        rule: String,
        formula: String,
        maximum: Option<String>,
    ) -> Result<()> {
        let rule = parse_formula_rule(&rule, formula, maximum)?;
        self.validation = self.validation.clone().allow_decimal_number_formula(rule);
        Ok(())
    }

    /// Allow dates that match a rule: a `Date` read as UTC, a Unix timestamp in
    /// seconds, an ISO 8601 string or the parts of a date. The rules 'between' and
    /// 'notBetween' have a second date, the maximum.
    #[napi]
    pub fn allow_date(
        &mut self,
        rule: String,
        #[napi(ts_arg_type = "Date | number | string | RuscDatetimeParts")] date: Unknown,
        #[napi(ts_arg_type = "Date | number | string | RuscDatetimeParts")] maximum: Option<
            Unknown,
        >,
    ) -> Result<()> {
        let parse = |date: &Unknown| datetime_from_js("validation date", date);
        let maximum = maximum.as_ref().map(parse).transpose()?;
        let rule = parse_rule(&rule, parse(&date)?, maximum)?;
        self.validation = self.validation.clone().allow_date(rule);
        Ok(())
    }

    /// Allow dates that match a rule against a formula. The rules 'between' and
    /// 'notBetween' have a second formula, the maximum.
    #[napi]
    pub fn allow_date_formula(
        &mut self,
        rule: String,
        formula: String,
        maximum: Option<String>,
    ) -> Result<()> {
        let rule = parse_formula_rule(&rule, formula, maximum)?;
        self.validation = self.validation.clone().allow_date_formula(rule);
        Ok(())
    }

    /// Allow times of day that match a rule: a string such as '09:30' or the parts
    /// of a time. The rules 'between' and 'notBetween' have a second time, the
    /// maximum.
    #[napi]
    pub fn allow_time(
        &mut self,
        rule: String,
        #[napi(ts_arg_type = "string | RuscTimeParts")] time: Unknown,
        #[napi(ts_arg_type = "string | RuscTimeParts")] maximum: Option<Unknown>,
    ) -> Result<()> {
        let parse = |time: &Unknown| time_from_js("validation time", time);
        let maximum = maximum.as_ref().map(parse).transpose()?;
        let rule = parse_rule(&rule, parse(&time)?, maximum)?;
        self.validation = self.validation.clone().allow_time(rule);
        Ok(())
    }

    /// Allow times that match a rule against a formula. The rules 'between' and
    /// 'notBetween' have a second formula, the maximum.
    #[napi]
    pub fn allow_time_formula(
        &mut self,
        rule: String,
        formula: String,
        maximum: Option<String>,
    ) -> Result<()> {
        let rule = parse_formula_rule(&rule, formula, maximum)?;
        self.validation = self.validation.clone().allow_time_formula(rule);
        Ok(())
    }

    /// Allow text whose length (number of characters) matches a rule
    #[napi]
    pub fn allow_text_length(&mut self, rule: String, length: f64) -> Result<()> {
        let rule_enum = parse_validation_rule(&rule, text_length("Text length", length)?)?;
        self.validation = self.validation.clone().allow_text_length(rule_enum);
        Ok(())
    }

    /// Allow text whose length is between two lengths (inclusive)
    #[napi]
    pub fn allow_text_length_between(&mut self, min: f64, max: f64) -> Result<()> {
        let rule = DataValidationRule::Between(
            text_length("Minimum text length", min)?,
            text_length("Maximum text length", max)?,
        );
        self.validation = self.validation.clone().allow_text_length(rule);
        Ok(())
    }

    /// Allow text whose length is not between two lengths
    #[napi]
    pub fn allow_text_length_not_between(&mut self, min: f64, max: f64) -> Result<()> {
        let rule = DataValidationRule::NotBetween(
            text_length("Minimum text length", min)?,
            text_length("Maximum text length", max)?,
        );
        self.validation = self.validation.clone().allow_text_length(rule);
        Ok(())
    }

    /// Allow text whose length matches a rule against a formula, e.g. a cell
    /// reference. The rules 'between' and 'notBetween' have a second formula, the
    /// maximum.
    #[napi]
    pub fn allow_text_length_formula(
        &mut self,
        rule: String,
        formula: String,
        maximum: Option<String>,
    ) -> Result<()> {
        let rule = match maximum {
            // This form has always taken an empty formula.
            None => parse_rule(&rule, Formula::new(formula), None)?,
            maximum => parse_formula_rule(&rule, formula, maximum)?,
        };
        self.validation = self.validation.clone().allow_text_length_formula(rule);
        Ok(())
    }

    /// Allow list validation with strings
    #[napi]
    pub fn allow_list_strings(&mut self, list: Vec<String>) -> Result<()> {
        let string_refs: Vec<&str> = list.iter().map(|s| s.as_str()).collect();
        self.validation = self
            .validation
            .clone()
            .allow_list_strings(&string_refs)
            .map_err(|e| {
                Error::new(Status::GenericFailure, format!("Failed to set list: {}", e))
            })?;
        Ok(())
    }

    /// Allow list validation from a formula/cell range
    #[napi]
    pub fn allow_list_formula(&mut self, formula: String) -> Result<()> {
        self.validation = self
            .validation
            .clone()
            .allow_list_formula(Formula::new(formula));
        Ok(())
    }

    /// Allow custom formula validation
    #[napi]
    pub fn allow_custom(&mut self, formula: String) -> Result<()> {
        self.validation = self.validation.clone().allow_custom(Formula::new(formula));
        Ok(())
    }

    /// Allow any value (mainly used for input messages)
    #[napi]
    pub fn allow_any_value(&mut self) -> Result<()> {
        self.validation = self.validation.clone().allow_any_value();
        Ok(())
    }

    /// Set whether to ignore blank cells
    #[napi]
    pub fn ignore_blank(&mut self, enable: bool) -> Result<()> {
        self.validation = self.validation.clone().ignore_blank(enable);
        Ok(())
    }

    /// Set whether to show the dropdown arrow
    #[napi]
    pub fn show_dropdown(&mut self, enable: bool) -> Result<()> {
        self.validation = self.validation.clone().show_dropdown(enable);
        Ok(())
    }

    /// Set whether to show the input message
    #[napi]
    pub fn show_input_message(&mut self, enable: bool) -> Result<()> {
        self.validation = self.validation.clone().show_input_message(enable);
        Ok(())
    }

    /// Set whether to show the error message
    #[napi]
    pub fn show_error_message(&mut self, enable: bool) -> Result<()> {
        self.validation = self.validation.clone().show_error_message(enable);
        Ok(())
    }

    /// Set the input message title
    #[napi]
    pub fn set_input_title(&mut self, title: String) -> Result<()> {
        if title.chars().count() > 32 {
            return Err(Error::new(
                Status::InvalidArg,
                "Input title must be 32 characters or less".to_string(),
            ));
        }
        self.validation = self
            .validation
            .clone()
            .set_input_title(title)
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to set input title: {}", e),
                )
            })?;
        Ok(())
    }

    /// Set the input message text
    #[napi]
    pub fn set_input_message(&mut self, message: String) -> Result<()> {
        if message.chars().count() > 255 {
            return Err(Error::new(
                Status::InvalidArg,
                "Input message must be 255 characters or less".to_string(),
            ));
        }
        self.validation = self
            .validation
            .clone()
            .set_input_message(message)
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to set input message: {}", e),
                )
            })?;
        Ok(())
    }

    /// Set the error message title
    #[napi]
    pub fn set_error_title(&mut self, title: String) -> Result<()> {
        if title.chars().count() > 32 {
            return Err(Error::new(
                Status::InvalidArg,
                "Error title must be 32 characters or less".to_string(),
            ));
        }
        self.validation = self
            .validation
            .clone()
            .set_error_title(title)
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to set error title: {}", e),
                )
            })?;
        Ok(())
    }

    /// Set the error message text
    #[napi]
    pub fn set_error_message(&mut self, message: String) -> Result<()> {
        if message.chars().count() > 255 {
            return Err(Error::new(
                Status::InvalidArg,
                "Error message must be 255 characters or less".to_string(),
            ));
        }
        self.validation = self
            .validation
            .clone()
            .set_error_message(message)
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to set error message: {}", e),
                )
            })?;
        Ok(())
    }

    /// Set the error style
    #[napi]
    pub fn set_error_style(&mut self, style: String) -> Result<()> {
        let style_enum = match style.as_str() {
            "stop" => DataValidationErrorStyle::Stop,
            "warning" => DataValidationErrorStyle::Warning,
            "information" => DataValidationErrorStyle::Information,
            _ => {
                return Err(Error::new(
                    Status::InvalidArg,
                    format!(
                        "Invalid error style: {}. Valid values: 'stop', 'warning', 'information'",
                        style
                    ),
                ));
            }
        };
        self.validation = self.validation.clone().set_error_style(style_enum);
        Ok(())
    }

    /// Apply the validation to several ranges, such as "B3:D6 I3:K6" or
    /// "$B$3:$D$6,$I$3:$K$6", instead of the range it is added to
    #[napi]
    pub fn set_multi_range(&mut self, range: String) -> Result<()> {
        let range = parse_multi_range(&range)?;
        self.validation = self.validation.clone().set_multi_range(range);
        Ok(())
    }

    /// Get the internal DataValidation object
    pub(crate) fn get_validation(&self) -> &DataValidation {
        &self.validation
    }
}

/// Parses a `ValidationRule` of the JavaScript API, or 'between' or 'notBetween'
/// with a maximum.
fn parse_rule<T: IntoDataValidationValue>(
    rule: &str,
    value: T,
    maximum: Option<T>,
) -> Result<DataValidationRule<T>> {
    match (rule, maximum) {
        ("between", Some(maximum)) => Ok(DataValidationRule::Between(value, maximum)),
        ("notBetween", Some(maximum)) => Ok(DataValidationRule::NotBetween(value, maximum)),
        ("between" | "notBetween", None) => Err(invalid_arg(format!(
            "Invalid validation rule: {rule} needs a minimum and a maximum"
        ))),
        (_, maximum) => {
            let parsed = parse_validation_rule(rule, value)?;
            if maximum.is_some() {
                return Err(invalid_arg(format!(
                    "The validation rule '{rule}' has one value"
                )));
            }
            Ok(parsed)
        }
    }
}

fn parse_formula_rule(
    rule: &str,
    formula: String,
    maximum: Option<String>,
) -> Result<DataValidationRule<Formula>> {
    let parse = |formula| check_formula("a data validation", formula).map(Formula::new);
    parse_rule(rule, parse(formula)?, maximum.map(parse).transpose()?)
}

/// Converts a JavaScript number to the integer type `rust_xlsxwriter` has for
/// whole number rules. `name` names the value in errors.
fn whole_value(name: &str, value: f64) -> Result<i32> {
    whole_number(name, value, f64::from(i32::MIN), f64::from(i32::MAX)).map(|value| value as i32)
}

/// Checks a number for a decimal rule. `name` names the value in errors.
fn finite_value(name: &str, value: f64) -> Result<f64> {
    if !value.is_finite() {
        return Err(invalid_arg(format!(
            "{name} must be a finite number, got {value}"
        )));
    }
    Ok(value)
}

/// Converts a JavaScript number to a text length, which Excel stores as a
/// non-negative integer. `name` names the value in errors.
fn text_length(name: &str, length: f64) -> Result<u32> {
    if length.fract() != 0.0 || !(0.0..=f64::from(u32::MAX)).contains(&length) {
        return Err(Error::new(
            Status::InvalidArg,
            format!("{name} must be a non-negative integer, got {length}"),
        ));
    }
    Ok(length as u32)
}
