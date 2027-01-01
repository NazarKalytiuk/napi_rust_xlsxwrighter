use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::Note;

use crate::utils::{object_height, object_width, parse_rgb_color, positive_number};

#[napi]
pub struct RuscNote {
    pub(crate) note: Note,
}

#[napi]
impl RuscNote {
    /// Create a new note with text
    #[napi(constructor)]
    pub fn new(text: String) -> Self {
        RuscNote {
            note: Note::new(text),
        }
    }

    /// Set the author name for the note
    #[napi]
    pub fn set_author(&mut self, name: String) -> Result<()> {
        if name.chars().count() > 52 {
            return Err(Error::new(
                Status::InvalidArg,
                "Author name must be less than 52 characters".to_string(),
            ));
        }
        self.note = self.note.clone().set_author(&name);
        Ok(())
    }

    /// Start the text of the note with the author name, or not (on by default)
    #[napi]
    pub fn add_author_prefix(&mut self, enable: bool) -> Result<()> {
        self.note = self.note.clone().add_author_prefix(enable);
        Ok(())
    }

    /// Replace the text of the note
    #[napi]
    pub fn reset_text(&mut self, text: String) -> Result<()> {
        self.note.reset_text(text);
        Ok(())
    }

    /// Set the width of the note in pixels
    #[napi]
    pub fn set_width(&mut self, width: f64) -> Result<()> {
        let width = object_width("The width of a note", width, 1.0)?;
        self.note = self.note.clone().set_width(width);
        Ok(())
    }

    /// Set the height of the note in pixels
    #[napi]
    pub fn set_height(&mut self, height: f64) -> Result<()> {
        let height = object_height("The height of a note", height, 1.0)?;
        self.note = self.note.clone().set_height(height);
        Ok(())
    }

    /// Set the background color of the note
    #[napi]
    pub fn set_background_color(&mut self, color: String) -> Result<()> {
        self.note = self
            .note
            .clone()
            .set_background_color(parse_rgb_color("color", &color)?);
        Ok(())
    }

    /// Set the font name of the note text (Tahoma by default)
    #[napi]
    pub fn set_font_name(&mut self, font_name: String) -> Result<()> {
        self.note = self.note.clone().set_font_name(font_name);
        Ok(())
    }

    /// Set the font size of the note text in points (8 by default)
    #[napi]
    pub fn set_font_size(&mut self, font_size: f64) -> Result<()> {
        let font_size = positive_number("The font size of a note", font_size)?;
        self.note = self.note.clone().set_font_size(font_size);
        Ok(())
    }

    /// Make the note visible by default (normally it's hidden until you hover over the cell)
    #[napi]
    pub fn set_visible(&mut self, visible: bool) -> Result<()> {
        self.note = self.note.clone().set_visible(visible);
        Ok(())
    }

    /// Set alt text for accessibility
    #[napi]
    pub fn set_alt_text(&mut self, alt_text: String) -> Result<()> {
        self.note = self.note.clone().set_alt_text(&alt_text);
        Ok(())
    }

    /// Get the internal Note object
    pub(crate) fn get_note(&self) -> &Note {
        &self.note
    }
}
