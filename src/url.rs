//! Links: plain data, so that a link written per row owns no Rust memory
//! between writes.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::Url;

use crate::utils::invalid_arg;

/// Excel's limit for the tip of a link, in UTF-16 code units.
const MAX_TIP_LEN: usize = 255;

/// The data of a JavaScript `Url`: the link, the text that a cell shows instead
/// of it and the tip shown when the mouse is over it.
#[napi(object)]
pub struct RuscUrlData {
    pub url: String,
    pub text: Option<String>,
    pub tip: Option<String>,
}

impl From<Either<String, RuscUrlData>> for RuscUrlData {
    fn from(url: Either<String, RuscUrlData>) -> Self {
        match url {
            Either::A(url) => Self {
                url,
                text: None,
                tip: None,
            },
            Either::B(data) => data,
        }
    }
}

/// The `rust_xlsxwriter` link for a `Url` or a URL string, which is checked when
/// it is written.
pub(crate) fn to_url(data: RuscUrlData) -> Result<Url> {
    let mut url = Url::new(data.url);
    if let Some(text) = data.text {
        url = url.set_text(text);
    }
    if let Some(tip) = data.tip {
        let length = tip.encode_utf16().count();
        if length > MAX_TIP_LEN {
            return Err(invalid_arg(format!(
                "The tip of a URL must be {MAX_TIP_LEN} characters or less, got {length}"
            )));
        }
        url = url.set_tip(tip);
    }
    Ok(url)
}

/// Whether a link to a website or a file has a `#` part, which
/// `rust_xlsxwriter` stores apart from the rest. It doesn't for an `internal:`
/// link.
pub(crate) fn has_external_fragment(url: &str) -> bool {
    !url.starts_with("internal:") && url.contains("://") && url.contains('#')
}

/// The link of an image or a shape, which has no text. `object` names it in
/// errors, e.g. `"an image"`.
pub(crate) fn to_object_url(object: &str, data: RuscUrlData) -> Result<Url> {
    if data.text.is_some() {
        return Err(invalid_arg(format!(
            "The link of {object} has no text: use a Url without setText()"
        )));
    }
    to_url(data)
}
