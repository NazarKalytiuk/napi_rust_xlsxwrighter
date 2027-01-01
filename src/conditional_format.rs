//! Conditional formats: value classes that mirror `rust_xlsxwriter`, and the
//! parsers they share with the short forms of `RuscWorksheet`.
//!
//! `rust_xlsxwriter` ignores a value that doesn't fit its rule, at most with a
//! warning on stderr, so the values are checked here.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{
    Color, ConditionalFormat2ColorScale, ConditionalFormat3ColorScale, ConditionalFormatAverage,
    ConditionalFormatAverageRule, ConditionalFormatBlank, ConditionalFormatCell,
    ConditionalFormatCellRule, ConditionalFormatCustomIcon, ConditionalFormatDataBar,
    ConditionalFormatDataBarAxisPosition, ConditionalFormatDataBarDirection, ConditionalFormatDate,
    ConditionalFormatDateRule, ConditionalFormatDuplicate, ConditionalFormatError,
    ConditionalFormatFormula, ConditionalFormatIconSet, ConditionalFormatIconType,
    ConditionalFormatText, ConditionalFormatTextRule, ConditionalFormatTop,
    ConditionalFormatTopRule, ConditionalFormatType, ConditionalFormatValue, ExcelDateTime,
    Formula, IntoConditionalFormatValue,
};

use crate::datetime::from_js_time;
use crate::format::RuscFormat;
use crate::formula::RuscFormulaData;
use crate::utils::{parse_multi_range, parse_rgb_color};

/// The longest text that Excel accepts in a formula, in UTF-16 units. Excel
/// stores the text of a rule in a formula.
const MAX_FORMULA_TEXT: usize = 255;

fn invalid_arg(message: impl Into<String>) -> Error {
    Error::new(Status::InvalidArg, message.into())
}

/// A conditional format of any type.
#[napi]
pub type RuscConditionalFormat<'a> = Either13<
    &'a RuscConditionalFormatCell,
    &'a RuscConditionalFormatText,
    &'a RuscConditionalFormatTop,
    &'a RuscConditionalFormatAverage,
    &'a RuscConditionalFormatDate,
    &'a RuscConditionalFormatFormula,
    &'a RuscConditionalFormatBlank,
    &'a RuscConditionalFormatError,
    &'a RuscConditionalFormatDuplicate,
    &'a RuscConditionalFormat2ColorScale,
    &'a RuscConditionalFormat3ColorScale,
    &'a RuscConditionalFormatDataBar,
    &'a RuscConditionalFormatIconSet,
>;

// ---------------------------------------------------------------------------
// Values
// ---------------------------------------------------------------------------

/// A JavaScript value that a rule compares cells with.
enum RuleValue {
    /// Text, never a formula, like a string written to a cell.
    Text(String),
    Number(f64),
    Boolean(bool),
    /// A JavaScript `Date`, read as UTC like a `Date` written to a cell.
    DateTime(ExcelDateTime),
    /// The text of a `Formula`, as given.
    Formula(String),
}

impl RuleValue {
    fn from_js(value: &Unknown<'_>) -> Result<Self> {
        // SAFETY: each `cast` follows the `get_type()` check for its type.
        match value.get_type()? {
            ValueType::String => Ok(Self::Text(unsafe { value.cast()? })),
            ValueType::Number => {
                let number: f64 = unsafe { value.cast()? };
                if !number.is_finite() {
                    return Err(invalid_arg(format!(
                        "A conditional format value must be a finite number, got {number}"
                    )));
                }
                Ok(Self::Number(number))
            }
            ValueType::Boolean => Ok(Self::Boolean(unsafe { value.cast()? })),
            ValueType::Object if value.is_date()? => {
                // SAFETY: `is_date()` established that this is a JavaScript Date.
                let time = unsafe { value.cast::<napi::JsDate>()? }.value_of()?;
                if time.is_nan() {
                    return Err(invalid_arg(
                        "Unsupported conditional format value: Invalid Date",
                    ));
                }
                from_js_time(time)
                    .map(Self::DateTime)
                    .map_err(|e| invalid_arg(format!("Invalid conditional format value: {e}")))
            }
            ValueType::Object if !value.is_array()? => {
                let data: RuscFormulaData = unsafe { value.cast()? };
                Ok(Self::Formula(check_formula(data.formula)?))
            }
            _ => Err(invalid_arg(
                "Unsupported conditional format value. Use a number, string, boolean, Date or Formula",
            )),
        }
    }

    fn from_optional_js(value: Option<Unknown<'_>>) -> Result<Option<Self>> {
        value.as_ref().map(Self::from_js).transpose()
    }

    /// The value as `rust_xlsxwriter` writes it in a cell rule.
    fn into_cell_value(self) -> Result<ConditionalFormatValue> {
        Ok(match self {
            // Quoted here because `rust_xlsxwriter` writes empty text as an
            // empty formula and takes any text between quotes as quoted.
            Self::Text(text) => {
                check_text_length(&text)?;
                format!("\"{}\"", text.replace('"', "\"\"")).into()
            }
            Self::Number(number) => number.into(),
            Self::Boolean(boolean) => boolean.into(),
            Self::DateTime(datetime) => datetime.into(),
            Self::Formula(formula) => Formula::new(formula).into(),
        })
    }
}

fn check_text_length(text: &str) -> Result<()> {
    let length = text.encode_utf16().count();
    if length > MAX_FORMULA_TEXT {
        return Err(invalid_arg(format!(
            "Conditional format text must be {MAX_FORMULA_TEXT} characters or less, got {length}"
        )));
    }
    Ok(())
}

/// The part of a formula string that Excel stores, without a leading `=` and
/// array formula braces, which `Formula::new()` removes.
fn formula_body(formula: &str) -> &str {
    let formula = formula
        .strip_prefix('{')
        .and_then(|formula| formula.strip_suffix('}'))
        .unwrap_or(formula);
    formula.strip_prefix('=').unwrap_or(formula).trim()
}

fn check_formula(formula: String) -> Result<String> {
    if formula_body(&formula).is_empty() {
        return Err(invalid_arg(
            "The formula of a conditional format must not be empty",
        ));
    }
    Ok(formula)
}

/// A limit of a color scale or data bar, or the lower limit of an icon.
type Limit = (ConditionalFormatType, ConditionalFormatValue);

/// Parses the type and value of a limit. `name` names the limit in errors, and
/// `without_value` lists the types it has besides the ones with a value.
fn parse_limit(
    name: &str,
    limit_type: &str,
    value: Option<RuleValue>,
    without_value: &[(&str, ConditionalFormatType)],
) -> Result<Limit> {
    if let Some((_, rule_type)) = without_value.iter().find(|(key, _)| *key == limit_type) {
        if value.is_some() {
            return Err(invalid_arg(format!(
                "A {name} of type '{limit_type}' has no value"
            )));
        }
        return Ok((*rule_type, 0.into()));
    }

    let (rule_type, expected) = match limit_type {
        "number" => (ConditionalFormatType::Number, "a number, Date or Formula"),
        "percent" => (ConditionalFormatType::Percent, "a number or Formula"),
        "percentile" => (ConditionalFormatType::Percentile, "a number or Formula"),
        "formula" => (
            ConditionalFormatType::Formula,
            "a Formula or formula string",
        ),
        _ => {
            let types = ["number", "percent", "percentile", "formula"]
                .iter()
                .chain(without_value.iter().map(|(key, _)| key))
                .map(|key| format!("'{key}'"))
                .collect::<Vec<_>>()
                .join(", ");
            return Err(invalid_arg(format!(
                "Invalid {name} type: {limit_type}. Valid values: {types}"
            )));
        }
    };
    let is_percentage = matches!(limit_type, "percent" | "percentile");

    let value = match (limit_type, value) {
        ("number" | "percent" | "percentile", Some(RuleValue::Number(number))) => {
            if is_percentage {
                check_percentage(name, limit_type, number)?;
            }
            number.into()
        }
        ("number", Some(RuleValue::DateTime(datetime))) => datetime.into(),
        ("formula", Some(RuleValue::Text(formula))) => Formula::new(check_formula(formula)?).into(),
        (_, Some(RuleValue::Formula(formula))) => {
            // `rust_xlsxwriter` checks a formula that is only a number, too.
            if let (true, Ok(number)) = (is_percentage, formula_body(&formula).parse()) {
                check_percentage(name, limit_type, number)?;
            }
            Formula::new(formula).into()
        }
        _ => {
            return Err(invalid_arg(format!(
                "A {name} of type '{limit_type}' needs {expected}"
            )));
        }
    };
    Ok((rule_type, value))
}

fn check_percentage(name: &str, limit_type: &str, number: f64) -> Result<()> {
    if !(0.0..=100.0).contains(&number) {
        return Err(invalid_arg(format!(
            "A {name} of type '{limit_type}' must be between 0 and 100, got {number}"
        )));
    }
    Ok(())
}

// ---------------------------------------------------------------------------
// Rules
// ---------------------------------------------------------------------------

/// Parses a `ConditionalFormatCellRule` of the JavaScript API, which compares
/// cells with one value.
pub(crate) fn parse_cell_rule<T: IntoConditionalFormatValue>(
    rule: &str,
    value: T,
) -> Result<ConditionalFormatCellRule<T>> {
    Ok(match rule {
        "greaterThan" => ConditionalFormatCellRule::GreaterThan(value),
        "lessThan" => ConditionalFormatCellRule::LessThan(value),
        "greaterThanOrEqual" => ConditionalFormatCellRule::GreaterThanOrEqualTo(value),
        "lessThanOrEqual" => ConditionalFormatCellRule::LessThanOrEqualTo(value),
        "equal" => ConditionalFormatCellRule::EqualTo(value),
        "notEqual" => ConditionalFormatCellRule::NotEqualTo(value),
        _ => {
            return Err(invalid_arg(format!(
                "Invalid cell rule: {rule}. Valid values: 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual', 'equal', 'notEqual'"
            )));
        }
    })
}

/// Parses a `ConditionalFormatTextRule` of the JavaScript API.
pub(crate) fn parse_text_rule(rule: &str, text: String) -> Result<ConditionalFormatTextRule> {
    Ok(match rule {
        "contains" => ConditionalFormatTextRule::Contains(text),
        "notContains" => ConditionalFormatTextRule::DoesNotContain(text),
        "beginsWith" => ConditionalFormatTextRule::BeginsWith(text),
        "endsWith" => ConditionalFormatTextRule::EndsWith(text),
        _ => {
            return Err(invalid_arg(format!(
                "Invalid text rule: {rule}. Valid values: 'contains', 'notContains', 'beginsWith', 'endsWith'"
            )));
        }
    })
}

/// Parses a `ConditionalFormatAverageRule` of the JavaScript API.
pub(crate) fn parse_average_rule(rule: &str) -> Result<ConditionalFormatAverageRule> {
    use ConditionalFormatAverageRule as Rule;
    Ok(match rule {
        "aboveAverage" => Rule::AboveAverage,
        "belowAverage" => Rule::BelowAverage,
        "equalOrAboveAverage" => Rule::EqualOrAboveAverage,
        "equalOrBelowAverage" => Rule::EqualOrBelowAverage,
        "oneStandardDeviationAbove" => Rule::OneStandardDeviationAbove,
        "oneStandardDeviationBelow" => Rule::OneStandardDeviationBelow,
        "twoStandardDeviationsAbove" => Rule::TwoStandardDeviationsAbove,
        "twoStandardDeviationsBelow" => Rule::TwoStandardDeviationsBelow,
        "threeStandardDeviationsAbove" => Rule::ThreeStandardDeviationsAbove,
        "threeStandardDeviationsBelow" => Rule::ThreeStandardDeviationsBelow,
        _ => {
            return Err(invalid_arg(format!(
                "Invalid average rule: {rule}. Valid values: 'aboveAverage', 'belowAverage', 'equalOrAboveAverage', 'equalOrBelowAverage', 'oneStandardDeviationAbove', 'oneStandardDeviationBelow', 'twoStandardDeviationsAbove', 'twoStandardDeviationsBelow', 'threeStandardDeviationsAbove', 'threeStandardDeviationsBelow'"
            )));
        }
    })
}

/// Parses a `ConditionalFormatTopRule` of the JavaScript API.
pub(crate) fn parse_top_rule(rule: &str, value: u16) -> Result<ConditionalFormatTopRule> {
    Ok(match rule {
        "top" => ConditionalFormatTopRule::Top(value),
        "bottom" => ConditionalFormatTopRule::Bottom(value),
        "topPercent" => ConditionalFormatTopRule::TopPercent(value),
        "bottomPercent" => ConditionalFormatTopRule::BottomPercent(value),
        _ => {
            return Err(invalid_arg(format!(
                "Invalid top/bottom rule: {rule}. Valid values: 'top', 'bottom', 'topPercent', 'bottomPercent'"
            )));
        }
    })
}

/// Parses a `ConditionalFormatDateRule` of the JavaScript API.
pub(crate) fn parse_date_rule(rule: &str) -> Result<ConditionalFormatDateRule> {
    Ok(match rule {
        "yesterday" => ConditionalFormatDateRule::Yesterday,
        "today" => ConditionalFormatDateRule::Today,
        "tomorrow" => ConditionalFormatDateRule::Tomorrow,
        "last7Days" => ConditionalFormatDateRule::Last7Days,
        "lastWeek" => ConditionalFormatDateRule::LastWeek,
        "thisWeek" => ConditionalFormatDateRule::ThisWeek,
        "nextWeek" => ConditionalFormatDateRule::NextWeek,
        "lastMonth" => ConditionalFormatDateRule::LastMonth,
        "thisMonth" => ConditionalFormatDateRule::ThisMonth,
        "nextMonth" => ConditionalFormatDateRule::NextMonth,
        _ => {
            return Err(invalid_arg(format!(
                "Invalid date rule: {rule}. Valid values: 'yesterday', 'today', 'tomorrow', 'last7Days', 'lastWeek', 'thisWeek', 'nextWeek', 'lastMonth', 'thisMonth', 'nextMonth'"
            )));
        }
    })
}

/// Parses a `ConditionalFormatIconType` of the JavaScript API.
pub(crate) fn parse_icon_type(icon_type: &str) -> Result<ConditionalFormatIconType> {
    use ConditionalFormatIconType as Icons;
    Ok(match icon_type {
        "threeArrows" => Icons::ThreeArrows,
        "threeArrowsGray" => Icons::ThreeArrowsGray,
        "threeFlags" => Icons::ThreeFlags,
        "threeTrafficLights" => Icons::ThreeTrafficLights,
        "threeTrafficLightsWithRim" => Icons::ThreeTrafficLightsWithRim,
        "threeSigns" => Icons::ThreeSigns,
        "threeSymbols" => Icons::ThreeSymbols,
        "threeSymbolsCircled" => Icons::ThreeSymbolsCircled,
        "threeStars" => Icons::ThreeStars,
        "threeTriangles" => Icons::ThreeTriangles,
        "fourArrows" => Icons::FourArrows,
        "fourArrowsGray" => Icons::FourArrowsGray,
        "fourRedToBlack" => Icons::FourRedToBlack,
        "fourHistograms" => Icons::FourHistograms,
        "fourTrafficLights" => Icons::FourTrafficLights,
        "fiveArrows" => Icons::FiveArrows,
        "fiveArrowsGray" => Icons::FiveArrowsGray,
        "fiveHistograms" => Icons::FiveHistograms,
        "fiveQuadrants" => Icons::FiveQuadrants,
        "fiveBoxes" => Icons::FiveBoxes,
        _ => {
            return Err(invalid_arg(format!(
                "Invalid icon set type: {icon_type}. Valid values: 'threeArrows', 'threeArrowsGray', 'threeFlags', 'threeTrafficLights', 'threeTrafficLightsWithRim', 'threeSigns', 'threeSymbols', 'threeSymbolsCircled', 'threeStars', 'threeTriangles', 'fourArrows', 'fourArrowsGray', 'fourRedToBlack', 'fourHistograms', 'fourTrafficLights', 'fiveArrows', 'fiveArrowsGray', 'fiveHistograms', 'fiveQuadrants', 'fiveBoxes'"
            )));
        }
    })
}

/// The number of icons in an icon set.
fn icon_count(icon_type: ConditionalFormatIconType) -> usize {
    use ConditionalFormatIconType as Icons;
    match icon_type {
        Icons::ThreeArrows
        | Icons::ThreeArrowsGray
        | Icons::ThreeFlags
        | Icons::ThreeTrafficLights
        | Icons::ThreeTrafficLightsWithRim
        | Icons::ThreeSigns
        | Icons::ThreeSymbols
        | Icons::ThreeSymbolsCircled
        | Icons::ThreeStars
        | Icons::ThreeTriangles => 3,
        Icons::FourArrows
        | Icons::FourArrowsGray
        | Icons::FourRedToBlack
        | Icons::FourHistograms
        | Icons::FourTrafficLights => 4,
        Icons::FiveArrows
        | Icons::FiveArrowsGray
        | Icons::FiveHistograms
        | Icons::FiveQuadrants
        | Icons::FiveBoxes => 5,
    }
}

// ---------------------------------------------------------------------------
// Classic rules
// ---------------------------------------------------------------------------

/// A conditional format that compares cells with a value.
#[napi]
pub struct RuscConditionalFormatCell {
    pub(crate) format: ConditionalFormatCell,
}

impl Default for RuscConditionalFormatCell {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormatCell {
    /// Create a cell rule; it needs `setRule`
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormatCell {
            format: ConditionalFormatCell::new(),
        }
    }

    /// Set the comparison: 'equal', 'notEqual', 'greaterThan', 'lessThan',
    /// 'greaterThanOrEqual' or 'lessThanOrEqual' with one value, 'between' or
    /// 'notBetween' with a minimum and a maximum
    #[napi]
    pub fn set_rule(
        &mut self,
        rule: String,
        #[napi(ts_arg_type = "string | number | boolean | Date | RuscFormulaData")] value: Unknown,
        #[napi(ts_arg_type = "string | number | boolean | Date | RuscFormulaData")] maximum: Option<
            Unknown,
        >,
    ) -> Result<&Self> {
        let value = RuleValue::from_js(&value)?.into_cell_value()?;
        let maximum = RuleValue::from_optional_js(maximum)?
            .map(RuleValue::into_cell_value)
            .transpose()?;
        let cell_rule = match (rule.as_str(), maximum) {
            ("between", Some(maximum)) => ConditionalFormatCellRule::Between(value, maximum),
            ("notBetween", Some(maximum)) => ConditionalFormatCellRule::NotBetween(value, maximum),
            ("between" | "notBetween", None) => {
                return Err(invalid_arg(format!(
                    "The cell rule '{rule}' needs a minimum and a maximum"
                )));
            }
            (_, maximum) => {
                let cell_rule = parse_cell_rule(&rule, value)?;
                if maximum.is_some() {
                    return Err(invalid_arg(format!("The cell rule '{rule}' has one value")));
                }
                cell_rule
            }
        };
        self.format = self.format.clone().set_rule(cell_rule);
        Ok(self)
    }
}

/// A conditional format for cells with a text.
#[napi]
pub struct RuscConditionalFormatText {
    pub(crate) format: ConditionalFormatText,
}

impl Default for RuscConditionalFormatText {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormatText {
    /// Create a text rule; it needs `setRule`
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormatText {
            format: ConditionalFormatText::new(),
        }
    }

    /// Set the rule: 'contains', 'notContains', 'beginsWith' or 'endsWith'
    #[napi]
    pub fn set_rule(&mut self, rule: String, text: String) -> Result<&Self> {
        check_text_length(&text)?;
        self.format = self.format.clone().set_rule(parse_text_rule(&rule, text)?);
        Ok(self)
    }
}

/// A conditional format for the highest or lowest values.
#[napi]
pub struct RuscConditionalFormatTop {
    pub(crate) format: ConditionalFormatTop,
}

impl Default for RuscConditionalFormatTop {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormatTop {
    /// Create a top/bottom rule: the top 10 values
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormatTop {
            format: ConditionalFormatTop::new(),
        }
    }

    /// Set the rule: 'top' or 'bottom' with a number of values from 1 to 1000,
    /// 'topPercent' or 'bottomPercent' with a percentage from 1 to 100
    #[napi]
    pub fn set_rule(&mut self, rule: String, value: f64) -> Result<&Self> {
        // Saturating is enough to parse the rule: the value is checked below.
        let top_rule = parse_top_rule(&rule, value as u16)?;
        let max = match top_rule {
            ConditionalFormatTopRule::Top(_) | ConditionalFormatTopRule::Bottom(_) => 1000.0,
            ConditionalFormatTopRule::TopPercent(_)
            | ConditionalFormatTopRule::BottomPercent(_) => 100.0,
        };
        if value.fract() != 0.0 || !(1.0..=max).contains(&value) {
            return Err(invalid_arg(format!(
                "The value of the rule '{rule}' must be a whole number from 1 to {max}, got {value}"
            )));
        }
        self.format = self.format.clone().set_rule(top_rule);
        Ok(self)
    }
}

/// A conditional format that compares cells with the average of the range.
#[napi]
pub struct RuscConditionalFormatAverage {
    pub(crate) format: ConditionalFormatAverage,
}

impl Default for RuscConditionalFormatAverage {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormatAverage {
    /// Create an average rule: values above the average
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormatAverage {
            format: ConditionalFormatAverage::new(),
        }
    }

    /// Set the rule, such as 'belowAverage' or 'twoStandardDeviationsAbove'
    #[napi]
    pub fn set_rule(&mut self, rule: String) -> Result<&Self> {
        self.format = self.format.clone().set_rule(parse_average_rule(&rule)?);
        Ok(self)
    }
}

/// A conditional format for dates relative to today.
#[napi]
pub struct RuscConditionalFormatDate {
    pub(crate) format: ConditionalFormatDate,
}

impl Default for RuscConditionalFormatDate {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormatDate {
    /// Create a date rule: yesterday
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormatDate {
            format: ConditionalFormatDate::new(),
        }
    }

    /// Set the rule, such as 'today' or 'last7Days'
    #[napi]
    pub fn set_rule(&mut self, rule: String) -> Result<&Self> {
        self.format = self.format.clone().set_rule(parse_date_rule(&rule)?);
        Ok(self)
    }
}

/// A conditional format for cells that a formula is true for.
#[napi]
pub struct RuscConditionalFormatFormula {
    pub(crate) format: ConditionalFormatFormula,
}

impl Default for RuscConditionalFormatFormula {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormatFormula {
    /// Create a formula rule; it needs `setRule`
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormatFormula {
            format: ConditionalFormatFormula::new(),
        }
    }

    /// Set the formula, written for the top left cell of the range
    #[napi]
    pub fn set_rule(&mut self, formula: RuscFormulaData) -> Result<&Self> {
        let formula = Formula::new(check_formula(formula.formula)?);
        self.format = self.format.clone().set_rule(formula);
        Ok(self)
    }
}

/// A conditional format for blank cells.
#[napi]
pub struct RuscConditionalFormatBlank {
    pub(crate) format: ConditionalFormatBlank,
}

impl Default for RuscConditionalFormatBlank {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormatBlank {
    /// Create a rule for blank cells
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormatBlank {
            format: ConditionalFormatBlank::new(),
        }
    }

    /// Match the cells that aren't blank
    #[napi]
    pub fn invert(&mut self) -> &Self {
        self.format = self.format.clone().invert();
        self
    }
}

/// A conditional format for cells with an error.
#[napi]
pub struct RuscConditionalFormatError {
    pub(crate) format: ConditionalFormatError,
}

impl Default for RuscConditionalFormatError {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormatError {
    /// Create a rule for cells with an error
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormatError {
            format: ConditionalFormatError::new(),
        }
    }

    /// Match the cells without an error
    #[napi]
    pub fn invert(&mut self) -> &Self {
        self.format = self.format.clone().invert();
        self
    }
}

/// A conditional format for values that occur more than once.
#[napi]
pub struct RuscConditionalFormatDuplicate {
    pub(crate) format: ConditionalFormatDuplicate,
}

impl Default for RuscConditionalFormatDuplicate {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormatDuplicate {
    /// Create a rule for duplicate values
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormatDuplicate {
            format: ConditionalFormatDuplicate::new(),
        }
    }

    /// Match the values that occur once
    #[napi]
    pub fn invert(&mut self) -> &Self {
        self.format = self.format.clone().invert();
        self
    }
}

// ---------------------------------------------------------------------------
// Color scales
// ---------------------------------------------------------------------------

/// A conditional format that colors cells on a scale of two colors.
#[napi]
pub struct RuscConditionalFormat2ColorScale {
    pub(crate) format: ConditionalFormat2ColorScale,
}

impl Default for RuscConditionalFormat2ColorScale {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormat2ColorScale {
    /// Create a color scale from the lowest value in yellow to the highest in
    /// green
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormat2ColorScale {
            format: ConditionalFormat2ColorScale::new(),
        }
    }

    /// Set where the scale starts: a 'number', 'percent', 'percentile' or
    /// 'formula' with its value
    #[napi]
    pub fn set_minimum(
        &mut self,
        limit_type: String,
        #[napi(ts_arg_type = "string | number | Date | RuscFormulaData")] value: Option<Unknown>,
    ) -> Result<&Self> {
        let (limit_type, value) = parse_limit(
            "minimum",
            &limit_type,
            RuleValue::from_optional_js(value)?,
            &[],
        )?;
        self.format = self.format.clone().set_minimum(limit_type, value);
        Ok(self)
    }

    /// Set where the scale ends: a 'number', 'percent', 'percentile' or
    /// 'formula' with its value
    #[napi]
    pub fn set_maximum(
        &mut self,
        limit_type: String,
        #[napi(ts_arg_type = "string | number | Date | RuscFormulaData")] value: Option<Unknown>,
    ) -> Result<&Self> {
        let (limit_type, value) = parse_limit(
            "maximum",
            &limit_type,
            RuleValue::from_optional_js(value)?,
            &[],
        )?;
        self.format = self.format.clone().set_maximum(limit_type, value);
        Ok(self)
    }

    /// Set the color of the minimum: a color name or `#RRGGBB`
    #[napi]
    pub fn set_minimum_color(&mut self, color: String) -> Result<&Self> {
        let color = parse_rgb_color("minimum color", &color)?;
        self.format = self.format.clone().set_minimum_color(color);
        Ok(self)
    }

    /// Set the color of the maximum: a color name or `#RRGGBB`
    #[napi]
    pub fn set_maximum_color(&mut self, color: String) -> Result<&Self> {
        let color = parse_rgb_color("maximum color", &color)?;
        self.format = self.format.clone().set_maximum_color(color);
        Ok(self)
    }
}

/// A conditional format that colors cells on a scale of three colors.
#[napi]
pub struct RuscConditionalFormat3ColorScale {
    pub(crate) format: ConditionalFormat3ColorScale,
}

impl Default for RuscConditionalFormat3ColorScale {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormat3ColorScale {
    /// Create a color scale from the lowest value in red through the 50th
    /// percentile in yellow to the highest value in green
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormat3ColorScale {
            format: ConditionalFormat3ColorScale::new(),
        }
    }

    /// Set where the scale starts: a 'number', 'percent', 'percentile' or
    /// 'formula' with its value
    #[napi]
    pub fn set_minimum(
        &mut self,
        limit_type: String,
        #[napi(ts_arg_type = "string | number | Date | RuscFormulaData")] value: Option<Unknown>,
    ) -> Result<&Self> {
        let (limit_type, value) = parse_limit(
            "minimum",
            &limit_type,
            RuleValue::from_optional_js(value)?,
            &[],
        )?;
        self.format = self.format.clone().set_minimum(limit_type, value);
        Ok(self)
    }

    /// Set the middle of the scale: a 'number', 'percent', 'percentile' or
    /// 'formula' with its value
    #[napi]
    pub fn set_midpoint(
        &mut self,
        limit_type: String,
        #[napi(ts_arg_type = "string | number | Date | RuscFormulaData")] value: Option<Unknown>,
    ) -> Result<&Self> {
        let (limit_type, value) = parse_limit(
            "midpoint",
            &limit_type,
            RuleValue::from_optional_js(value)?,
            &[],
        )?;
        self.format = self.format.clone().set_midpoint(limit_type, value);
        Ok(self)
    }

    /// Set where the scale ends: a 'number', 'percent', 'percentile' or
    /// 'formula' with its value
    #[napi]
    pub fn set_maximum(
        &mut self,
        limit_type: String,
        #[napi(ts_arg_type = "string | number | Date | RuscFormulaData")] value: Option<Unknown>,
    ) -> Result<&Self> {
        let (limit_type, value) = parse_limit(
            "maximum",
            &limit_type,
            RuleValue::from_optional_js(value)?,
            &[],
        )?;
        self.format = self.format.clone().set_maximum(limit_type, value);
        Ok(self)
    }

    /// Set the color of the minimum: a color name or `#RRGGBB`
    #[napi]
    pub fn set_minimum_color(&mut self, color: String) -> Result<&Self> {
        let color = parse_rgb_color("minimum color", &color)?;
        self.format = self.format.clone().set_minimum_color(color);
        Ok(self)
    }

    /// Set the color of the midpoint: a color name or `#RRGGBB`
    #[napi]
    pub fn set_midpoint_color(&mut self, color: String) -> Result<&Self> {
        let color = parse_rgb_color("midpoint color", &color)?;
        self.format = self.format.clone().set_midpoint_color(color);
        Ok(self)
    }

    /// Set the color of the maximum: a color name or `#RRGGBB`
    #[napi]
    pub fn set_maximum_color(&mut self, color: String) -> Result<&Self> {
        let color = parse_rgb_color("maximum color", &color)?;
        self.format = self.format.clone().set_maximum_color(color);
        Ok(self)
    }
}

// ---------------------------------------------------------------------------
// Data bars
// ---------------------------------------------------------------------------

/// A conditional format that shows a bar in each cell.
#[napi]
pub struct RuscConditionalFormatDataBar {
    pub(crate) format: ConditionalFormatDataBar,
    /// The border colors that were set. Setting a fill color in
    /// `rust_xlsxwriter` also sets the color of its border, so these are set
    /// again after it.
    border_color: Option<Color>,
    negative_border_color: Option<Color>,
}

impl Default for RuscConditionalFormatDataBar {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormatDataBar {
    /// Create a data bar: blue, red for negative values, with a gradient fill
    /// and automatic limits
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormatDataBar {
            format: ConditionalFormatDataBar::new(),
            border_color: None,
            negative_border_color: None,
        }
    }

    /// Set the value of the shortest bar: 'automatic', 'lowest', or a 'number',
    /// 'percent', 'percentile' or 'formula' with its value
    #[napi]
    pub fn set_minimum(
        &mut self,
        limit_type: String,
        #[napi(ts_arg_type = "string | number | Date | RuscFormulaData")] value: Option<Unknown>,
    ) -> Result<&Self> {
        let (limit_type, value) = parse_limit(
            "minimum",
            &limit_type,
            RuleValue::from_optional_js(value)?,
            &[
                ("automatic", ConditionalFormatType::Automatic),
                ("lowest", ConditionalFormatType::Lowest),
            ],
        )?;
        self.format = self.format.clone().set_minimum(limit_type, value);
        Ok(self)
    }

    /// Set the value of the longest bar: 'automatic', 'highest', or a 'number',
    /// 'percent', 'percentile' or 'formula' with its value
    #[napi]
    pub fn set_maximum(
        &mut self,
        limit_type: String,
        #[napi(ts_arg_type = "string | number | Date | RuscFormulaData")] value: Option<Unknown>,
    ) -> Result<&Self> {
        let (limit_type, value) = parse_limit(
            "maximum",
            &limit_type,
            RuleValue::from_optional_js(value)?,
            &[
                ("automatic", ConditionalFormatType::Automatic),
                ("highest", ConditionalFormatType::Highest),
            ],
        )?;
        self.format = self.format.clone().set_maximum(limit_type, value);
        Ok(self)
    }

    /// Set the color of the bars: a color name or `#RRGGBB`. The border gets
    /// the same color unless it has its own.
    #[napi]
    pub fn set_fill_color(&mut self, color: String) -> Result<&Self> {
        let color = parse_rgb_color("fill color", &color)?;
        self.format = self
            .format
            .clone()
            .set_fill_color(color)
            .set_border_color(self.border_color.unwrap_or(color));
        Ok(self)
    }

    /// Set the color of the border: a color name or `#RRGGBB`
    #[napi]
    pub fn set_border_color(&mut self, color: String) -> Result<&Self> {
        let color = parse_rgb_color("border color", &color)?;
        self.format = self.format.clone().set_border_color(color);
        self.border_color = Some(color);
        Ok(self)
    }

    /// Set the color of the bars of negative values: a color name or `#RRGGBB`.
    /// Their border gets the same color unless it has its own.
    #[napi]
    pub fn set_negative_fill_color(&mut self, color: String) -> Result<&Self> {
        let color = parse_rgb_color("negative fill color", &color)?;
        self.format = self
            .format
            .clone()
            .set_negative_fill_color(color)
            .set_negative_border_color(self.negative_border_color.unwrap_or(color));
        Ok(self)
    }

    /// Set the color of the border of negative values: a color name or
    /// `#RRGGBB`
    #[napi]
    pub fn set_negative_border_color(&mut self, color: String) -> Result<&Self> {
        let color = parse_rgb_color("negative border color", &color)?;
        self.format = self.format.clone().set_negative_border_color(color);
        self.negative_border_color = Some(color);
        Ok(self)
    }

    /// Fill the bars with a solid color instead of a gradient
    #[napi]
    pub fn set_solid_fill(&mut self, enable: bool) -> &Self {
        self.format = self.format.clone().set_solid_fill(enable);
        self
    }

    /// Draw the bars without a border
    #[napi]
    pub fn set_border_off(&mut self, enable: bool) -> &Self {
        self.format = self.format.clone().set_border_off(enable);
        self
    }

    /// Set the direction of the bars: 'context', 'leftToRight' or 'rightToLeft'
    #[napi]
    pub fn set_direction(&mut self, direction: String) -> Result<&Self> {
        let direction = match direction.as_str() {
            "context" => ConditionalFormatDataBarDirection::Context,
            "leftToRight" => ConditionalFormatDataBarDirection::LeftToRight,
            "rightToLeft" => ConditionalFormatDataBarDirection::RightToLeft,
            _ => {
                return Err(invalid_arg(format!(
                    "Invalid data bar direction: {direction}. Use 'context', 'leftToRight' or 'rightToLeft'"
                )));
            }
        };
        self.format = self.format.clone().set_direction(direction);
        Ok(self)
    }

    /// Show the bars without the values of the cells
    #[napi]
    pub fn set_bar_only(&mut self, enable: bool) -> &Self {
        self.format = self.format.clone().set_bar_only(enable);
        self
    }

    /// Set the position of the axis: 'automatic', 'midpoint' or 'none'
    #[napi]
    pub fn set_axis_position(&mut self, position: String) -> Result<&Self> {
        let position = match position.as_str() {
            "automatic" => ConditionalFormatDataBarAxisPosition::Automatic,
            "midpoint" => ConditionalFormatDataBarAxisPosition::Midpoint,
            "none" => ConditionalFormatDataBarAxisPosition::None,
            _ => {
                return Err(invalid_arg(format!(
                    "Invalid data bar axis position: {position}. Use 'automatic', 'midpoint' or 'none'"
                )));
            }
        };
        self.format = self.format.clone().set_axis_position(position);
        Ok(self)
    }

    /// Set the color of the axis: a color name or `#RRGGBB`
    #[napi]
    pub fn set_axis_color(&mut self, color: String) -> Result<&Self> {
        let color = parse_rgb_color("axis color", &color)?;
        self.format = self.format.clone().set_axis_color(color);
        Ok(self)
    }
}

// ---------------------------------------------------------------------------
// Icon sets
// ---------------------------------------------------------------------------

/// A conditional format that shows an icon in each cell.
#[napi]
pub struct RuscConditionalFormatIconSet {
    /// The settings besides the icons, which `build` adds: in
    /// `rust_xlsxwriter` a new icon type discards the icons set before it.
    format: ConditionalFormatIconSet,
    icon_type: Option<ConditionalFormatIconType>,
    icons: Option<Vec<ConditionalFormatCustomIcon>>,
}

impl Default for RuscConditionalFormatIconSet {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormatIconSet {
    /// Create an icon set; it needs `setIconType`
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormatIconSet {
            format: ConditionalFormatIconSet::new(),
            icon_type: None,
            icons: None,
        }
    }

    /// Set the icons, such as 'threeArrows' or 'fiveBoxes'
    #[napi]
    pub fn set_icon_type(&mut self, icon_type: String) -> Result<&Self> {
        self.icon_type = Some(parse_icon_type(&icon_type)?);
        Ok(self)
    }

    /// Reverse the order of the icons
    #[napi]
    pub fn reverse_icons(&mut self, enable: bool) -> &Self {
        self.format = self.format.clone().reverse_icons(enable);
        self
    }

    /// Show the icons without the values of the cells
    #[napi]
    pub fn show_icons_only(&mut self, enable: bool) -> &Self {
        self.format = self.format.clone().show_icons_only(enable);
        self
    }

    /// Set a rule or another icon for each icon of the set, from the lowest to
    /// the highest values. The icon set keeps a copy.
    #[napi]
    pub fn set_icons(&mut self, icons: Vec<&RuscConditionalFormatCustomIcon>) -> Result<&Self> {
        // `rust_xlsxwriter` replaces the rule of the first icon.
        if icons
            .first()
            .is_some_and(|icon| !icon.is_zero_percent || icon.greater_than)
        {
            return Err(invalid_arg(
                "The first icon is for the lowest values: its rule must stay at 0 percent, without setGreaterThan()",
            ));
        }
        self.icons = Some(icons.iter().map(|icon| icon.icon.clone()).collect());
        Ok(self)
    }

    /// The icon set as added to a worksheet.
    pub(crate) fn build(&self) -> Result<ConditionalFormatIconSet> {
        let icon_type = self.icon_type.ok_or_else(|| {
            invalid_arg("A conditional format icon set needs an icon type: call setIconType()")
        })?;
        let format = self.format.clone().set_icon_type(icon_type);
        let Some(icons) = &self.icons else {
            return Ok(format);
        };
        let count = icon_count(icon_type);
        if icons.len() != count {
            return Err(invalid_arg(format!(
                "The icon type has {count} icons, but setIcons() got {}",
                icons.len()
            )));
        }
        Ok(format.set_icons(icons))
    }
}

/// The rule and the icon for one of the icons of an icon set.
#[napi]
pub struct RuscConditionalFormatCustomIcon {
    icon: ConditionalFormatCustomIcon,
    /// Whether the rule is 0 percent, the only one for the first icon.
    is_zero_percent: bool,
    greater_than: bool,
    no_icon: bool,
}

impl Default for RuscConditionalFormatCustomIcon {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscConditionalFormatCustomIcon {
    /// Create an icon that is the same as in the icon set, for values from 0
    /// percent
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscConditionalFormatCustomIcon {
            icon: ConditionalFormatCustomIcon::new(),
            is_zero_percent: true,
            greater_than: false,
            no_icon: false,
        }
    }

    /// Set the lowest value with this icon: a 'number', 'percent', 'percentile'
    /// or 'formula' with its value
    #[napi]
    pub fn set_rule(
        &mut self,
        limit_type: String,
        #[napi(ts_arg_type = "string | number | Date | RuscFormulaData")] value: Option<Unknown>,
    ) -> Result<&Self> {
        let value = RuleValue::from_optional_js(value)?;
        let is_zero_percent =
            limit_type == "percent" && matches!(value, Some(RuleValue::Number(0.0)));
        let (limit_type, value) = parse_limit("icon rule", &limit_type, value, &[])?;
        self.icon = self.icon.clone().set_rule(limit_type, value);
        self.is_zero_percent = is_zero_percent;
        Ok(self)
    }

    /// Use another icon: the one at `index`, from 0, of an icon type
    #[napi]
    pub fn set_icon_type(&mut self, icon_type: String, index: f64) -> Result<&Self> {
        let icons = parse_icon_type(&icon_type)?;
        let last = icon_count(icons) - 1;
        if index.fract() != 0.0 || !(0.0..=last as f64).contains(&index) {
            return Err(invalid_arg(format!(
                "The icon index of '{icon_type}' must be a whole number from 0 to {last}, got {index}"
            )));
        }
        self.icon = self.icon.clone().set_icon_type(icons, index as u8);
        Ok(self)
    }

    /// Show no icon
    #[napi]
    pub fn set_no_icon(&mut self, enable: bool) -> &Self {
        // Any call in `rust_xlsxwriter` makes the icon a custom one, which only
        // Excel 2010 and later show.
        if enable != self.no_icon {
            self.icon = self.icon.clone().set_no_icon(enable);
            self.no_icon = enable;
        }
        self
    }

    /// Show the icon for values greater than the one of the rule, and not for
    /// the value itself
    #[napi]
    pub fn set_greater_than(&mut self, enable: bool) -> &Self {
        self.icon = self.icon.clone().set_greater_than(enable);
        self.greater_than = enable;
        self
    }
}

// ---------------------------------------------------------------------------
// Setters that several classes have
// ---------------------------------------------------------------------------

macro_rules! impl_multi_range {
    ($($class:ident)*) => {$(
        #[napi]
        impl $class {
            /// Apply the rule to several ranges, such as "B3:D6 I3:K6" or
            /// "$B$3:$D$6,$I$3:$K$6", instead of the range it is added to
            #[napi]
            pub fn set_multi_range(&mut self, range: String) -> Result<&Self> {
                let range = parse_multi_range(&range)?;
                self.format = self.format.clone().set_multi_range(range);
                Ok(self)
            }
        }
    )*};
}

impl_multi_range!(
    RuscConditionalFormatCell
    RuscConditionalFormatText
    RuscConditionalFormatTop
    RuscConditionalFormatAverage
    RuscConditionalFormatDate
    RuscConditionalFormatFormula
    RuscConditionalFormatBlank
    RuscConditionalFormatError
    RuscConditionalFormatDuplicate
    RuscConditionalFormat2ColorScale
    RuscConditionalFormat3ColorScale
    RuscConditionalFormatDataBar
    RuscConditionalFormatIconSet
);

// Color scales, data bars and icon sets have neither a format nor Excel's "Stop
// If True". `rust_xlsxwriter` accepts the latter for them, but doesn't write it.
macro_rules! impl_format_and_stop {
    ($($class:ident)*) => {$(
        #[napi]
        impl $class {
            /// Set the format of the cells that match the rule. The
            /// conditional format keeps a copy.
            #[napi]
            pub fn set_format(&mut self, format: &RuscFormat) -> &Self {
                self.format = self.format.clone().set_format(&*format.to_format());
                self
            }

            /// Don't apply the rules added later to the cells that match this one
            #[napi]
            pub fn set_stop_if_true(&mut self, enable: bool) -> &Self {
                self.format = self.format.clone().set_stop_if_true(enable);
                self
            }
        }
    )*};
}

impl_format_and_stop!(
    RuscConditionalFormatCell
    RuscConditionalFormatText
    RuscConditionalFormatTop
    RuscConditionalFormatAverage
    RuscConditionalFormatDate
    RuscConditionalFormatFormula
    RuscConditionalFormatBlank
    RuscConditionalFormatError
    RuscConditionalFormatDuplicate
);
