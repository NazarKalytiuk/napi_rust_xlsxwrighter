//! The images of worksheet headers and footers.
//!
//! Excel shows such an image only where the text of its section has a picture
//! placeholder. `rust_xlsxwriter` looks for one when the image is set, but not
//! when the text changes later, and takes the literal text `&&G` for one.

use napi::bindgen_prelude::*;
use rust_xlsxwriter::HeaderImagePosition;

/// A section of a header or footer.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum Section {
    Left,
    Center,
    Right,
}

impl Section {
    /// Parses a `HeaderImagePosition` of the JavaScript API.
    pub(crate) fn parse(position: &str) -> Result<Self> {
        match position {
            "left" => Ok(Self::Left),
            "center" => Ok(Self::Center),
            "right" => Ok(Self::Right),
            _ => Err(Error::new(
                Status::InvalidArg,
                format!("Invalid image position: {position}. Use 'left', 'center' or 'right'"),
            )),
        }
    }

    fn name(self) -> &'static str {
        match self {
            Self::Left => "left",
            Self::Center => "center",
            Self::Right => "right",
        }
    }

    /// The control code that starts the section.
    fn code(self) -> &'static str {
        match self {
            Self::Left => "&L",
            Self::Center => "&C",
            Self::Right => "&R",
        }
    }
}

impl From<Section> for HeaderImagePosition {
    fn from(section: Section) -> Self {
        match section {
            Section::Left => Self::Left,
            Section::Center => Self::Center,
            Section::Right => Self::Right,
        }
    }
}

/// The header or the footer of a worksheet.
pub(crate) struct HeaderFooter {
    /// `"header"` or `"footer"`, for errors.
    name: &'static str,
    /// The sections whose text has a picture placeholder.
    placeholders: Vec<Section>,
    /// The sections that have an image.
    images: Vec<Section>,
}

impl HeaderFooter {
    pub(crate) fn new(name: &'static str) -> Self {
        Self {
            name,
            placeholders: Vec::new(),
            images: Vec::new(),
        }
    }

    /// Records a new text. Fails if it has no placeholder for an image that is
    /// already set, which Excel would no longer show.
    pub(crate) fn set_text(&mut self, text: &str) -> Result<()> {
        let placeholders = picture_sections(text);
        if let Some(section) = self.images.iter().find(|i| !placeholders.contains(i)) {
            return Err(Error::new(
                Status::InvalidArg,
                format!(
                    "The {} section of the {} has an image: keep '&[Picture]' after '{}' in the text",
                    section.name(),
                    self.name,
                    section.code(),
                ),
            ));
        }
        self.placeholders = placeholders;
        Ok(())
    }

    /// Sets an image with `set`, if the text has a placeholder for it.
    pub(crate) fn set_image<T>(
        &mut self,
        section: Section,
        set: impl FnOnce(HeaderImagePosition) -> std::result::Result<T, rust_xlsxwriter::XlsxError>,
    ) -> Result<()> {
        if !self.placeholders.contains(&section) {
            return Err(Error::new(
                Status::InvalidArg,
                format!(
                    "The {} section of the {} has no picture placeholder: first set a text with '{}&[Picture]'",
                    section.name(),
                    self.name,
                    section.code(),
                ),
            ));
        }
        set(section.into()).map_err(|e| {
            Error::new(
                Status::InvalidArg,
                format!("Failed to set {} image: {e}", self.name),
            )
        })?;
        if !self.images.contains(&section) {
            self.images.push(section);
        }
        Ok(())
    }
}

/// The sections of a header or footer text that have a picture placeholder,
/// `&[Picture]` or `&G`.
fn picture_sections(text: &str) -> Vec<Section> {
    let mut sections = Vec::new();
    let mut section = None;
    let mut rest = text;
    while let Some((_, code)) = rest.split_once('&') {
        // `&&` is a literal ampersand.
        rest = code.strip_prefix('&').unwrap_or(code);
        if rest.len() < code.len() {
            continue;
        }
        if code.starts_with("[Picture]") || code.starts_with('G') {
            sections.extend(section);
        } else if let Some(start) = [Section::Left, Section::Center, Section::Right]
            .into_iter()
            .find(|s| code.starts_with(&s.code()[1..]))
        {
            section = Some(start);
        }
    }
    sections
}
