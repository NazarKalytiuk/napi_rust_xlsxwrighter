// Button module for Excel form control buttons
use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::Button;

use crate::utils::{object_height, object_width, parse_object_movement};

#[napi]
pub struct RuscButton {
    pub(crate) button: Button,
}

impl Default for RuscButton {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscButton {
    /// Create a new Button
    #[napi(factory)]
    pub fn new() -> Self {
        RuscButton {
            button: Button::new(),
        }
    }

    /// Set the button caption/text
    #[napi]
    pub fn set_caption(&mut self, caption: String) -> &Self {
        self.button = self.button.clone().set_caption(&caption);
        self
    }

    /// Set the VBA macro to run when button is clicked
    #[napi]
    pub fn set_macro(&mut self, macro_name: String) -> &Self {
        self.button = self.button.clone().set_macro(&macro_name);
        self
    }

    /// Set the button width in pixels
    #[napi]
    pub fn set_width(&mut self, width: f64) -> Result<&Self> {
        let width = object_width("The width of a button", width, 1.0)?;
        self.button = self.button.clone().set_width(width);
        Ok(self)
    }

    /// Set the button height in pixels
    #[napi]
    pub fn set_height(&mut self, height: f64) -> Result<&Self> {
        let height = object_height("The height of a button", height, 1.0)?;
        self.button = self.button.clone().set_height(height);
        Ok(self)
    }

    /// Set the button alt text for accessibility
    #[napi]
    pub fn set_alt_text(&mut self, alt_text: String) -> &Self {
        self.button = self.button.clone().set_alt_text(&alt_text);
        self
    }

    /// Set how the button moves and sizes with cells
    #[napi]
    pub fn set_object_movement(&mut self, option: String) -> Result<&Self> {
        let movement = parse_object_movement(&option)?;
        self.button = self.button.clone().set_object_movement(movement);
        Ok(self)
    }

    /// Get the internal button reference
    pub(crate) fn get_button(&self) -> &Button {
        &self.button
    }
}
