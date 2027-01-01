//! Conditions of autofilter columns.
//!
//! `rust_xlsxwriter` ignores a condition that Excel doesn't have, at most with a
//! warning on stderr, so the conditions are checked here.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{FilterCondition, FilterCriteria};

use crate::utils::invalid_arg;

/// How many custom conditions Excel has for a column.
const MAX_CUSTOM_CONDITIONS: u32 = 2;

/// A value that a condition compares cells with.
enum FilterValue {
    Text(String),
    Number(f64),
}

impl FilterValue {
    fn from_js(value: Either<String, f64>) -> Result<Self> {
        match value {
            // The file has the same text for 5 and '5', and Excel finds numbers
            // and texts with both, but `rust_xlsxwriter` only with the number.
            Either::A(text) => Ok(match text.parse::<f64>() {
                Ok(number) if number.is_finite() && number.to_string() == text => {
                    Self::Number(number)
                }
                _ => Self::Text(text),
            }),
            Either::B(number) if number.is_finite() => Ok(Self::Number(number)),
            Either::B(number) => Err(invalid_arg(format!(
                "A filter value must be a finite number, got {number}"
            ))),
        }
    }
}

/// Parses a `FilterCriteria` of the JavaScript API.
fn parse_criteria(criteria: &str) -> Result<FilterCriteria> {
    Ok(match criteria {
        "equal" => FilterCriteria::EqualTo,
        "notEqual" => FilterCriteria::NotEqualTo,
        "greaterThan" => FilterCriteria::GreaterThan,
        "greaterThanOrEqual" => FilterCriteria::GreaterThanOrEqualTo,
        "lessThan" => FilterCriteria::LessThan,
        "lessThanOrEqual" => FilterCriteria::LessThanOrEqualTo,
        "beginsWith" => FilterCriteria::BeginsWith,
        "notBeginsWith" => FilterCriteria::DoesNotBeginWith,
        "endsWith" => FilterCriteria::EndsWith,
        "notEndsWith" => FilterCriteria::DoesNotEndWith,
        "contains" => FilterCriteria::Contains,
        "notContains" => FilterCriteria::DoesNotContain,
        _ => {
            return Err(invalid_arg(format!(
                "Invalid filter criteria: {criteria}. Valid values: 'equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'beginsWith', 'notBeginsWith', 'endsWith', 'notEndsWith', 'contains', 'notContains'"
            )));
        }
    })
}

/// Why `rust_xlsxwriter` would hide other rows than Excel for a custom condition;
/// `None` if it hides the same ones.
fn automatic_hiding_problem(criteria: FilterCriteria, text: Option<&str>) -> Option<&'static str> {
    use FilterCriteria as Criteria;
    if matches!(
        criteria,
        Criteria::NotEqualTo
            | Criteria::DoesNotBeginWith
            | Criteria::DoesNotEndWith
            | Criteria::DoesNotContain
    ) {
        return Some("rows with numbers or empty cells would be hidden, which Excel shows");
    }
    let text = text?;
    let is_pattern = matches!(
        criteria,
        Criteria::BeginsWith | Criteria::EndsWith | Criteria::Contains
    );
    if (is_pattern || criteria == Criteria::EqualTo) && text.contains(['*', '?', '~']) {
        return Some("'*', '?' and '~' would be compared as text, but are wildcards in Excel");
    }
    if is_pattern && text.trim() != text {
        return Some("spaces around the text would be ignored, which Excel compares");
    }
    None
}

/// The filter condition of a column in an autofilter range: a list of values or
/// one or two custom conditions.
#[napi]
pub struct RuscFilterCondition {
    condition: FilterCondition,
    /// Whether the condition has list values or blanks.
    is_list: bool,
    custom_conditions: u32,
    /// Whether one of two custom conditions is enough.
    is_or: bool,
    /// Why the rows can't be hidden automatically.
    hiding_problem: Option<String>,
}

impl Default for RuscFilterCondition {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscFilterCondition {
    /// Create a filter condition; it needs list values, blanks or a custom filter
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscFilterCondition {
            condition: FilterCondition::new(),
            is_list: false,
            custom_conditions: 0,
            is_or: false,
            hiding_problem: None,
        }
    }

    /// Show the cells with a value, besides those added before
    #[napi]
    pub fn add_list_filter(&mut self, value: Either<String, f64>) -> Result<&Self> {
        self.check_is_list()?;
        let condition = self.condition.clone();
        self.condition = match FilterValue::from_js(value)? {
            FilterValue::Text(text) if text.trim().is_empty() => {
                return Err(invalid_arg(
                    "A list filter needs a text that isn't blank: use addListBlanksFilter() for blank cells",
                ));
            }
            FilterValue::Text(text) => condition.add_list_filter(text.as_str()),
            FilterValue::Number(number) => condition.add_list_filter(number),
        };
        self.is_list = true;
        Ok(self)
    }

    /// Show blank cells, besides those with a value added before
    #[napi]
    pub fn add_list_blanks_filter(&mut self) -> Result<&Self> {
        self.check_is_list()?;
        self.condition = self.condition.clone().add_list_blanks_filter();
        self.is_list = true;
        Ok(self)
    }

    /// Show the cells that compare to a value, such as 'greaterThan' 4000. Two
    /// conditions must both be true, unless `addCustomBooleanOr` is called.
    #[napi]
    pub fn add_custom_filter(
        &mut self,
        criteria: String,
        value: Either<String, f64>,
    ) -> Result<&Self> {
        let parsed = parse_criteria(&criteria)?;
        if self.is_list {
            return Err(mixed_conditions());
        }
        if self.custom_conditions == MAX_CUSTOM_CONDITIONS {
            return Err(invalid_arg(format!(
                "A column has at most {MAX_CUSTOM_CONDITIONS} custom filters"
            )));
        }

        let condition = self.condition.clone();
        let (condition, problem) = match FilterValue::from_js(value)? {
            // Excel stores "is not blank" as a comparison with one space.
            FilterValue::Text(text)
                if text.trim().is_empty() && !(criteria == "notEqual" && text == " ") =>
            {
                return Err(invalid_arg(
                    "A custom filter needs a text that isn't blank: use addListBlanksFilter() for blank cells, or 'notEqual' with ' ' for all others",
                ));
            }
            FilterValue::Text(text) => (
                condition.add_custom_filter(parsed, text.as_str()),
                automatic_hiding_problem(parsed, Some(&text)),
            ),
            FilterValue::Number(number) => (
                condition.add_custom_filter(parsed, number),
                automatic_hiding_problem(parsed, None),
            ),
        };
        self.condition = condition;
        self.custom_conditions += 1;
        if let (Some(problem), None) = (problem, &self.hiding_problem) {
            self.hiding_problem = Some(format!("for '{criteria}' {problem}"));
        }
        Ok(self)
    }

    /// Show the cells that one of two custom filters is true for
    #[napi]
    pub fn add_custom_boolean_or(&mut self) -> Result<&Self> {
        if self.is_list {
            return Err(invalid_arg(
                "List filters are always combined with 'or': addCustomBooleanOr() is for two custom filters",
            ));
        }
        self.condition = self.condition.clone().add_custom_boolean_or();
        self.is_or = true;
        Ok(self)
    }
}

impl RuscFilterCondition {
    /// The `rust_xlsxwriter` condition, if it is complete and, for `automatic`
    /// hiding, if the right rows would be hidden.
    pub(crate) fn complete(&self, automatic: bool) -> Result<&FilterCondition> {
        if self.is_or && self.custom_conditions != MAX_CUSTOM_CONDITIONS {
            return Err(invalid_arg(
                "addCustomBooleanOr() needs two custom filters to combine",
            ));
        }
        if !self.is_list && self.custom_conditions == 0 {
            return Err(invalid_arg(
                "A filter condition needs a value: call addListFilter(), addListBlanksFilter() or addCustomFilter()",
            ));
        }
        match &self.hiding_problem {
            Some(problem) if automatic => Err(invalid_arg(format!(
                "This filter can't hide rows automatically: {problem}. Call filterAutomaticOff() first and hide the rows that don't match with setRowHidden()"
            ))),
            _ => Ok(&self.condition),
        }
    }

    fn check_is_list(&self) -> Result<()> {
        if self.custom_conditions > 0 || self.is_or {
            return Err(mixed_conditions());
        }
        Ok(())
    }
}

fn mixed_conditions() -> Error {
    invalid_arg("A column has either list filters or custom filters, not both")
}
