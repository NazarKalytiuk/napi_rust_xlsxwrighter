use std::hash::{DefaultHasher, Hash, Hasher};
use std::path::Path;

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{Image, XlsxError};

use crate::url::{RuscUrlData, to_url};
use crate::utils::{invalid_arg, parse_object_movement};

/// Wrapper for Image to insert images into worksheets
#[napi]
pub struct RuscImage {
    /// Always `Some` between calls; `update` takes the image out while it
    /// applies a `rust_xlsxwriter` setter, which consumes the image.
    image: Option<Image>,
    /// Identifies the bytes of the image file, as `rust_xlsxwriter` does.
    data_hash: u64,
    description: ImageDescription,
    /// Whether the link is an external one with a `#fragment`.
    has_link_fragment: bool,
}

/// The settings that `rust_xlsxwriter` stores once for all embedded copies of
/// an image file. `Image` has no getters for them.
#[derive(Clone, Default, PartialEq, Eq)]
pub(crate) struct ImageDescription {
    alt_text: String,
    decorative: bool,
}

/// Excel's limit for an alt text, in UTF-16 code units.
const MAX_ALT_TEXT_LEN: usize = 255;

#[napi]
impl RuscImage {
    /// Create a new Image from a file path
    /// Supports PNG, JPG, GIF, and BMP formats
    #[napi(factory)]
    pub fn new(path: String) -> Result<RuscImage> {
        Self::from_file(Path::new(&path)).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to load image: {}", e),
            )
        })
    }

    /// Create an Image from a buffer (a Buffer or any Uint8Array)
    #[napi(factory)]
    pub fn new_from_buffer(buffer: Uint8Array) -> Result<RuscImage> {
        Self::from_data(&buffer).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to load image from buffer: {}", e),
            )
        })
    }

    /// The width of the image file in pixels, whatever the image is scaled to
    #[napi]
    pub fn width(&self) -> f64 {
        self.get_image().width()
    }

    /// The height of the image file in pixels, whatever the image is scaled to
    #[napi]
    pub fn height(&self) -> f64 {
        self.get_image().height()
    }

    /// The horizontal resolution of the image file in dots per inch
    #[napi]
    pub fn width_dpi(&self) -> f64 {
        self.get_image().width_dpi()
    }

    /// The vertical resolution of the image file in dots per inch
    #[napi]
    pub fn height_dpi(&self) -> f64 {
        self.get_image().height_dpi()
    }

    /// Set the width of the image in pixels
    #[napi]
    pub fn set_width(&mut self, width: u32) -> &Self {
        self.update(|image| image.set_width(width));
        self
    }

    /// Set the height of the image in pixels
    #[napi]
    pub fn set_height(&mut self, height: u32) -> &Self {
        self.update(|image| image.set_height(height));
        self
    }

    /// Scale the width of the image as a percentage
    #[napi]
    pub fn set_scale_width(&mut self, scale: f64) -> &Self {
        self.update(|image| image.set_scale_width(scale));
        self
    }

    /// Scale the height of the image as a percentage
    #[napi]
    pub fn set_scale_height(&mut self, scale: f64) -> &Self {
        self.update(|image| image.set_scale_height(scale));
        self
    }

    /// Scale the image to a specific size maintaining or ignoring aspect ratio
    #[napi]
    pub fn set_scale_to_size(&mut self, width: f64, height: f64, keep_aspect_ratio: bool) -> &Self {
        self.update(|image| image.set_scale_to_size(width, height, keep_aspect_ratio));
        self
    }

    /// Set alt text for the image (for accessibility)
    #[napi]
    pub fn set_alt_text(&mut self, alt_text: String) -> &Self {
        // `rust_xlsxwriter` ignores a longer text.
        if alt_text.encode_utf16().count() <= MAX_ALT_TEXT_LEN {
            self.description.alt_text.clone_from(&alt_text);
        }
        self.update(|image| image.set_alt_text(alt_text));
        self
    }

    /// Set the image as decorative (no alt text required)
    #[napi]
    pub fn set_decorative(&mut self, enable: bool) -> &Self {
        self.description.decorative = enable;
        self.update(|image| image.set_decorative(enable));
        self
    }

    /// Set how the image moves and sizes with cells
    /// Options: 'moveAndSize', 'moveOnly', 'none', 'moveAndSizeAfter'
    #[napi]
    pub fn set_object_movement(&mut self, option: String) -> Result<&Self> {
        let movement = parse_object_movement(&option)?;
        self.update(|image| image.set_object_movement(movement));
        Ok(self)
    }

    /// Add a URL link to the image, with an optional tip but without a text
    #[napi]
    pub fn set_url(&mut self, url: Either<String, RuscUrlData>) -> Result<&Self> {
        let url = RuscUrlData::from(url);
        if url.text.is_some() {
            return Err(invalid_arg(
                "The link of an image has no text: use a Url without setText()",
            ));
        }
        let has_link_fragment =
            !url.url.starts_with("internal:") && url.url.contains("://") && url.url.contains('#');
        let url_obj = to_url(url)?;
        // `set_url` drops the image when it rejects the URL, so it gets a copy.
        let image =
            self.get_image().clone().set_url(url_obj).map_err(|e| {
                Error::new(Status::GenericFailure, format!("Failed to set URL: {}", e))
            })?;
        self.image = Some(image);
        self.has_link_fragment = has_link_fragment;
        Ok(self)
    }

    fn from_file(path: &Path) -> std::result::Result<Self, XlsxError> {
        let mut file = Self::from_data(&std::fs::read(path)?)?;
        // Like `Image::new()`, which doesn't give access to the bytes.
        if let Some(name) = path.file_stem() {
            file.update(|image| image.set_vml_name(name.to_string_lossy()));
        }
        Ok(file)
    }

    fn from_data(data: &[u8]) -> std::result::Result<Self, XlsxError> {
        let image = Image::new_from_buffer(data)?;
        let mut hasher = DefaultHasher::new();
        data.hash(&mut hasher);
        Ok(Self {
            image: Some(image),
            data_hash: hasher.finish(),
            description: ImageDescription::default(),
            has_link_fragment: false,
        })
    }

    pub(crate) fn data_hash(&self) -> u64 {
        self.data_hash
    }

    pub(crate) fn description(&self) -> &ImageDescription {
        &self.description
    }

    pub(crate) fn has_link_fragment(&self) -> bool {
        self.has_link_fragment
    }

    pub(crate) fn get_image(&self) -> &Image {
        self.image.as_ref().expect("image is set between calls")
    }

    /// Applies a setter without copying the image, which owns the bytes of the
    /// image file.
    fn update(&mut self, set: impl FnOnce(Image) -> Image) {
        self.image = self.image.take().map(set);
    }
}
