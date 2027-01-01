// Properties module for document metadata
use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{DocProperties, ExcelDateTime};

use crate::datetime::whole_second_from_js;
use crate::utils::{finite_number, invalid_arg};

/// Excel's limit for the name and the text of a custom property, in UTF-16 code
/// units.
const MAX_CUSTOM_TEXT_LEN: usize = 255;

/// The value of a custom property, in the types that Excel's dialog has. It
/// shows integers and other numbers as one type.
#[derive(Clone)]
enum CustomValue {
    Text(String),
    Integer(i32),
    Number(f64),
    Bool(bool),
    Date(ExcelDateTime),
}

impl CustomValue {
    /// Reads the value of the property `name`.
    fn from_js(name: &str, value: &Unknown<'_>) -> Result<Self> {
        // SAFETY: each `cast` follows the `get_type()` check for its type.
        match value.get_type()? {
            ValueType::String => {
                let text: String = unsafe { value.cast()? };
                check_custom_text(&format!("The value of the custom property '{name}'"), &text)?;
                Ok(Self::Text(text))
            }
            ValueType::Number => {
                let number = finite_number(
                    &format!("The value of the custom property '{name}'"),
                    unsafe { value.cast()? },
                )?;
                let integer = number as i32;
                Ok(if f64::from(integer) == number {
                    Self::Integer(integer)
                } else {
                    Self::Number(number)
                })
            }
            ValueType::Boolean => Ok(Self::Bool(unsafe { value.cast()? })),
            ValueType::Object if value.is_date()? => {
                whole_second_from_js("custom property date", value).map(Self::Date)
            }
            _ => Err(invalid_arg(format!(
                "Unsupported value of the custom property '{name}'. Use a string, a number, a boolean or a Date"
            ))),
        }
    }
}

fn check_custom_text(name: &str, text: &str) -> Result<()> {
    let length = text.encode_utf16().count();
    if length <= MAX_CUSTOM_TEXT_LEN {
        return Ok(());
    }
    Err(invalid_arg(format!(
        "{name} must be {MAX_CUSTOM_TEXT_LEN} characters or less, got {length}"
    )))
}

#[napi]
pub struct RuscDocProperties {
    properties: DocProperties,
    /// The custom properties in the order in which they were first set.
    custom: Vec<(String, CustomValue)>,
}

impl Default for RuscDocProperties {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscDocProperties {
    /// Create a new DocProperties struct
    #[napi(factory)]
    pub fn new() -> Self {
        RuscDocProperties {
            properties: DocProperties::new(),
            custom: Vec::new(),
        }
    }

    /// Set the document author
    #[napi]
    pub fn set_author(&mut self, author: String) -> &Self {
        self.properties = self.properties.clone().set_author(&author);
        self
    }

    /// Set the document title
    #[napi]
    pub fn set_title(&mut self, title: String) -> &Self {
        self.properties = self.properties.clone().set_title(&title);
        self
    }

    /// Set the document subject
    #[napi]
    pub fn set_subject(&mut self, subject: String) -> &Self {
        self.properties = self.properties.clone().set_subject(&subject);
        self
    }

    /// Set the document comment
    #[napi]
    pub fn set_comment(&mut self, comment: String) -> &Self {
        self.properties = self.properties.clone().set_comment(&comment);
        self
    }

    /// Set the document company
    #[napi]
    pub fn set_company(&mut self, company: String) -> &Self {
        self.properties = self.properties.clone().set_company(&company);
        self
    }

    /// Set the document manager
    #[napi]
    pub fn set_manager(&mut self, manager: String) -> &Self {
        self.properties = self.properties.clone().set_manager(&manager);
        self
    }

    /// Set the document status
    #[napi]
    pub fn set_status(&mut self, status: String) -> &Self {
        self.properties = self.properties.clone().set_status(&status);
        self
    }

    /// Set the document category
    #[napi]
    pub fn set_category(&mut self, category: String) -> &Self {
        self.properties = self.properties.clone().set_category(&category);
        self
    }

    /// Set the document keywords
    #[napi]
    pub fn set_keywords(&mut self, keywords: String) -> &Self {
        self.properties = self.properties.clone().set_keywords(&keywords);
        self
    }

    /// Set the document hyperlink base
    #[napi]
    pub fn set_hyperlink_base(&mut self, base: String) -> &Self {
        self.properties = self.properties.clone().set_hyperlink_base(&base);
        self
    }

    /// Set the creation time of the document, instead of the time of the save:
    /// a `Date`, a Unix timestamp in seconds, an ISO 8601 string or an object
    /// with the parts, in UTC
    #[napi]
    pub fn set_creation_datetime(
        &mut self,
        #[napi(ts_arg_type = "Date | number | string | RuscDatetimeParts")] datetime: Unknown<'_>,
    ) -> Result<&Self> {
        let datetime = whole_second_from_js("creation date", &datetime)?;
        self.properties = self.properties.clone().set_creation_datetime(&datetime);
        Ok(self)
    }

    /// Set a custom property, or replace the one with the same name. Upper and
    /// lower case are the same in names.
    #[napi]
    pub fn set_custom_property(
        &mut self,
        name: String,
        #[napi(ts_arg_type = "string | number | boolean | Date")] value: Unknown<'_>,
    ) -> Result<&Self> {
        if name.trim().is_empty() {
            return Err(invalid_arg(
                "The name of a custom property must not be empty",
            ));
        }
        check_custom_text("The name of a custom property", &name)?;
        let value = CustomValue::from_js(&name, &value)?;

        let key = name.to_lowercase();
        match self
            .custom
            .iter_mut()
            .find(|(n, _)| n.to_lowercase() == key)
        {
            Some(property) => *property = (name, value),
            None => self.custom.push((name, value)),
        }
        Ok(self)
    }

    /// The `rust_xlsxwriter` properties.
    pub(crate) fn to_properties(&self) -> DocProperties {
        self.custom.iter().fold(
            self.properties.clone(),
            |properties, (name, value)| match value {
                CustomValue::Text(text) => properties.set_custom_property(name, text),
                CustomValue::Integer(number) => properties.set_custom_property(name, *number),
                CustomValue::Number(number) => properties.set_custom_property(name, *number),
                CustomValue::Bool(value) => properties.set_custom_property(name, *value),
                CustomValue::Date(date) => properties.set_custom_property(name, date),
            },
        )
    }
}
