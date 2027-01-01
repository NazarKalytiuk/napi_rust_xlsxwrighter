//! JavaScript dates, and the number formats that make Excel display a datetime
//! as a date rather than as its serial number.

use std::cell::OnceCell;
use std::sync::Arc;

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{ExcelDateTime, Format, XlsxError};

use crate::format::RuscFormat;
use crate::utils::{invalid_arg, number_between, whole_number};

/// Milliseconds in a day, the unit of an Excel serial datetime.
const MS_PER_DAY: f64 = 86_400_000.0;

/// Excel's dates, 1900-01-01T00:00:00Z up to but excluding
/// 10000-01-01T00:00:00Z, as milliseconds since the Unix epoch.
const EXCEL_TIME_RANGE: std::ops::Range<f64> = -2_208_988_800_000.0..253_402_300_800_000.0;

/// The Excel datetime of a JavaScript `Date`, from its milliseconds since the
/// Unix epoch (`Date.prototype.getTime()`), read as UTC.
pub(crate) fn from_js_time(time: f64) -> std::result::Result<ExcelDateTime, XlsxError> {
    if !EXCEL_TIME_RANGE.contains(&time) {
        return Err(XlsxError::DateTimeRangeError(
            "Date outside Excel's range of 1900-01-01 to 9999-12-31 (UTC)".to_string(),
        ));
    }
    let seconds = (time / 1000.0).floor();
    from_unix_time(seconds as i64, time - seconds * 1000.0)
}

/// The Excel datetime of a Unix timestamp in seconds, which can have a fraction.
pub(crate) fn from_timestamp(timestamp: f64) -> std::result::Result<ExcelDateTime, XlsxError> {
    // Casting to an integer would turn NaN into 0, a valid timestamp.
    if timestamp.is_nan() {
        return Err(XlsxError::DateTimeRangeError(
            "Unix timestamp is NaN".to_string(),
        ));
    }
    let seconds = timestamp.floor();
    from_unix_time(seconds as i64, (timestamp - seconds) * 1000.0)
}

/// The date of the parts that the datetime methods of a worksheet take.
/// Excel's first day, 0 January 1900, is 31 December 1899 here.
pub(crate) fn from_ymd(year: f64, month: f64, day: f64) -> Result<ExcelDateTime> {
    let year = whole_number("The year", year, 1899.0, 9999.0)? as u16;
    let month = whole_number("The month", month, 1.0, 12.0)? as u8;
    let day = whole_number("The day", day, 1.0, 31.0)? as u8;
    ExcelDateTime::from_ymd(year, month, day)
        .map_err(|e| invalid_arg(format!("Failed to create datetime from ymd: {e}")))
}

/// Adds the time of the parts that the datetime methods of a worksheet take to a
/// date. Like `rust_xlsxwriter`, it takes hours past the end of the day.
pub(crate) fn and_hms(date: ExcelDateTime, hour: f64, min: f64, sec: f64) -> Result<ExcelDateTime> {
    let hour = whole_number("The hour", hour, 0.0, f64::from(u16::MAX))? as u16;
    let min = whole_number("The minute", min, 0.0, 60.0)? as u8;
    let sec = number_between("The second", sec, 0.0, 59.999)?;
    date.and_hms(hour, min, sec)
        .map_err(|e| invalid_arg(format!("Failed to add time: {e}")))
}

/// The Excel datetime `millis` milliseconds, less than a second, after a Unix
/// timestamp.
fn from_unix_time(seconds: i64, millis: f64) -> std::result::Result<ExcelDateTime, XlsxError> {
    // `from_timestamp` checks the 1900-9999 range and handles Excel's 1900 leap
    // year; the milliseconds are then added to the serial value.
    let datetime = ExcelDateTime::from_timestamp(seconds)?;
    if millis == 0.0 {
        return Ok(datetime);
    }
    ExcelDateTime::from_serial_datetime(datetime.to_excel() + millis / MS_PER_DAY)
}

/// A date and optional time of day, as an object with its parts.
#[napi(object)]
pub struct RuscDatetimeParts {
    pub year: f64,
    pub month: f64,
    pub day: f64,
    pub hour: Option<f64>,
    pub min: Option<f64>,
    pub sec: Option<f64>,
}

/// A time of day, as an object with its parts.
#[napi(object)]
pub struct RuscTimeParts {
    pub hour: f64,
    pub min: Option<f64>,
    pub sec: Option<f64>,
}

/// The Excel datetime of a JavaScript `Date`, read as UTC. `name` names the value
/// in errors, e.g. `"validation date"`.
pub(crate) fn from_js_date(name: &str, date: &Unknown<'_>) -> Result<ExcelDateTime> {
    from_js_time(js_date_time(name, date)?).map_err(|e| invalid_arg(format!("Invalid {name}: {e}")))
}

/// The milliseconds since the Unix epoch of a JavaScript `Date`.
fn js_date_time(name: &str, date: &Unknown<'_>) -> Result<f64> {
    if !date.is_date()? {
        return Err(invalid_arg(format!("Unsupported {name}: expected a Date")));
    }
    // SAFETY: `is_date()` established that this is a JavaScript Date.
    let time = unsafe { date.cast::<napi::JsDate>()? }.value_of()?;
    if time.is_nan() {
        return Err(invalid_arg(format!("Unsupported {name}: Invalid Date")));
    }
    Ok(time)
}

/// The Excel datetime of a JavaScript value in one of the forms that
/// `writeDatetime()` takes: a `Date`, a Unix timestamp in seconds, an ISO 8601
/// string or an object with the parts. Unlike there, every part is checked.
pub(crate) fn datetime_from_js(name: &str, value: &Unknown<'_>) -> Result<ExcelDateTime> {
    read_datetime(name, value, |seconds| seconds)
}

/// Like [`datetime_from_js()`], but without the fraction of a second. Document
/// properties have whole seconds, and `rust_xlsxwriter` writes a wrong date for
/// an `ExcelDateTime` made from a serial number, as one with milliseconds is.
pub(crate) fn whole_second_from_js(name: &str, value: &Unknown<'_>) -> Result<ExcelDateTime> {
    read_datetime(name, value, f64::floor)
}

/// Reads a datetime for [`datetime_from_js()`]. `round` rounds its seconds.
fn read_datetime(name: &str, value: &Unknown<'_>, round: fn(f64) -> f64) -> Result<ExcelDateTime> {
    let invalid = |e: XlsxError| invalid_arg(format!("Invalid {name}: {e}"));
    // SAFETY: each `cast` follows the `get_type()` check for its type.
    match value.get_type()? {
        ValueType::Number => {
            from_timestamp(round(unsafe { value.cast::<f64>()? })).map_err(invalid)
        }
        ValueType::String => {
            let text: String = unsafe { value.cast()? };
            let (date, time) = parse_datetime(&text).ok_or_else(|| {
                invalid_arg(format!(
                    "Invalid {name}: {text}. Use 'YYYY-MM-DD' or 'YYYY-MM-DDTHH:MM:SS'"
                ))
            })?;
            datetime_from_parts(name, date, time, round)
        }
        ValueType::Object if value.is_date()? => {
            let time = js_date_time(name, value)?;
            let millis = time.rem_euclid(1000.0);
            from_js_time(time - millis + round(millis / 1000.0) * 1000.0).map_err(invalid)
        }
        ValueType::Object if !value.is_array()? => {
            let parts: RuscDatetimeParts = unsafe { value.cast()? };
            let time = match (parts.hour, parts.min, parts.sec) {
                (None, None, None) => None,
                (hour, min, sec) => Some([hour, min, sec].map(Option::unwrap_or_default)),
            };
            datetime_from_parts(name, [parts.year, parts.month, parts.day], time, round)
        }
        _ => Err(invalid_arg(format!(
            "Unsupported {name}. Use a Date, a Unix timestamp, an ISO 8601 string or an object with year, month and day"
        ))),
    }
}

/// The Excel time of a JavaScript value: a string such as `'09:30'` or an object
/// with the parts. Excel stores a time of day as a fraction of a day.
pub(crate) fn time_from_js(name: &str, value: &Unknown<'_>) -> Result<ExcelDateTime> {
    // SAFETY: each `cast` follows the `get_type()` check for its type.
    let time = match value.get_type()? {
        ValueType::String => {
            let text: String = unsafe { value.cast()? };
            parse_time(text.trim()).ok_or_else(|| {
                invalid_arg(format!(
                    "Invalid {name}: {text}. Use 'HH:MM', 'HH:MM:SS' or 'HH:MM:SS.sss'"
                ))
            })?
        }
        ValueType::Object if !value.is_date()? && !value.is_array()? => {
            let parts: RuscTimeParts = unsafe { value.cast()? };
            [
                parts.hour,
                parts.min.unwrap_or_default(),
                parts.sec.unwrap_or_default(),
            ]
        }
        _ => {
            return Err(invalid_arg(format!(
                "Unsupported {name}. Use a string such as '09:30' or an object with hour, min and sec"
            )));
        }
    };
    let (hour, min, sec) = check_time(name, time)?;
    ExcelDateTime::from_hms(hour, min, sec).map_err(|e| invalid_arg(format!("Invalid {name}: {e}")))
}

fn datetime_from_parts(
    name: &str,
    [year, month, day]: [f64; 3],
    time: Option<[f64; 3]>,
    round: fn(f64) -> f64,
) -> Result<ExcelDateTime> {
    let invalid = |e: XlsxError| invalid_arg(format!("Invalid {name}: {e}"));
    let year = whole_number(&format!("The year of a {name}"), year, 1900.0, 9999.0)?;
    let month = whole_number(&format!("The month of a {name}"), month, 1.0, 12.0)?;
    let day = whole_number(&format!("The day of a {name}"), day, 1.0, 31.0)?;
    let date = ExcelDateTime::from_ymd(year as u16, month as u8, day as u8).map_err(invalid)?;
    match time {
        Some(time) => {
            let (hour, min, sec) = check_time(name, time)?;
            date.and_hms(hour, min, round(sec)).map_err(invalid)
        }
        None => Ok(date),
    }
}

/// Checks the hour, minute and second of a time of day. `rust_xlsxwriter` takes
/// any hour, 60 minutes and negative seconds.
fn check_time(name: &str, [hour, min, sec]: [f64; 3]) -> Result<(u16, u8, f64)> {
    let hour = whole_number(&format!("The hour of a {name}"), hour, 0.0, 23.0)?;
    let min = whole_number(&format!("The minute of a {name}"), min, 0.0, 59.0)?;
    if !(0.0..=59.999).contains(&sec) {
        return Err(invalid_arg(format!(
            "The second of a {name} must be from 0 to 59.999, got {sec}"
        )));
    }
    Ok((hour as u16, min as u8, sec))
}

/// Parses an ISO 8601 date with an optional time into their parts.
/// `ExcelDateTime::parse_from_str()` reads a part that isn't a number as 0.
fn parse_datetime(text: &str) -> Option<([f64; 3], Option<[f64; 3]>)> {
    let text = text.trim();
    let (date, time) = match text.split_once(['T', ' ']) {
        Some((date, time)) => {
            let time = parse_time(time.strip_suffix('Z').unwrap_or(time))?;
            (date, Some(time))
        }
        None => (text, None),
    };
    let mut parts = date.split('-');
    let date = [
        digits(parts.next()?, 4)?,
        digits(parts.next()?, 2)?,
        digits(parts.next()?, 2)?,
    ];
    parts.next().is_none().then_some((date, time))
}

/// Parses `HH:MM`, `HH:MM:SS` or `HH:MM:SS.sss` into the parts of a time.
fn parse_time(text: &str) -> Option<[f64; 3]> {
    let mut parts = text.split(':');
    let hour = digits(parts.next()?, 2)?;
    let min = digits(parts.next()?, 2)?;
    let sec = match parts.next() {
        Some(sec) => {
            let (whole, fraction) = sec.split_once('.').unwrap_or((sec, "0"));
            digits(whole, 2)?;
            digits(fraction, usize::MAX)?;
            sec.parse().ok()?
        }
        None => 0.0,
    };
    parts.next().is_none().then_some([hour, min, sec])
}

/// Parses a number of one to `max_len` decimal digits.
fn digits(text: &str, max_len: usize) -> Option<f64> {
    let is_number =
        (1..=max_len).contains(&text.len()) && text.bytes().all(|byte| byte.is_ascii_digit());
    is_number.then(|| text.parse().ok()).flatten()
}

/// What a datetime holds, which picks the number format it is shown with.
#[derive(Clone, Copy)]
enum DateTimeKind {
    Date,
    DateTime,
    Time,
}

impl DateTimeKind {
    fn of(datetime: &ExcelDateTime) -> Self {
        let serial = datetime.to_excel();
        if serial < 1.0 {
            Self::Time
        } else if serial.fract() == 0.0 {
            Self::Date
        } else {
            Self::DateTime
        }
    }

    /// Excel's built-in number format for a typed value of this kind, which
    /// Excel shows in the viewer's locale: `m/d/yyyy`, `m/d/yyyy h:mm` and
    /// `h:mm:ss` in en-US.
    fn num_format_index(self) -> u8 {
        match self {
            Self::Date => 14,
            Self::DateTime => 22,
            Self::Time => 21,
        }
    }

    fn slot(self) -> usize {
        self as usize
    }
}

/// The formats for the datetimes of one write call, built on first use.
///
/// A datetime needs a number format to display as a date. A cell format with
/// its own number format is used as it is; otherwise the datetime gets the cell
/// format with Excel's built-in number format for its kind.
pub(crate) struct DateTimeFormats {
    format: Option<Arc<Format>>,
    /// Whether `format` has a number format of its own.
    has_num_format: bool,
    formats: [OnceCell<Format>; 3],
}

impl DateTimeFormats {
    pub(crate) fn new(format: Option<&RuscFormat>) -> Self {
        Self {
            format: format.map(RuscFormat::to_format),
            has_num_format: format.is_some_and(RuscFormat::has_num_format),
            formats: Default::default(),
        }
    }

    /// The format to write `datetime` with.
    pub(crate) fn get(&self, datetime: &ExcelDateTime) -> &Format {
        if let (Some(format), true) = (&self.format, self.has_num_format) {
            return format;
        }
        let kind = DateTimeKind::of(datetime);
        self.formats[kind.slot()].get_or_init(|| {
            self.format
                .as_deref()
                .cloned()
                .unwrap_or_default()
                .set_num_format_index(kind.num_format_index())
        })
    }
}
