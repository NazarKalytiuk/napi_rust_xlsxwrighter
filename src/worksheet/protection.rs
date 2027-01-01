//! Worksheet protection.

use napi::bindgen_prelude::*;
use napi_derive::napi;

use super::RuscWorksheet;
use crate::protection::RuscProtectionOptions;
use crate::utility::range;
use crate::utils::OrJsError;

#[napi]
impl RuscWorksheet {
    /// Protect the worksheet from editing
    #[napi]
    pub fn protect(&self) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.protect();
            Ok(())
        })
    }

    /// Protect the worksheet with a password
    #[napi]
    pub fn protect_with_password(&self, password: String) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.protect_with_password(&password);
            Ok(())
        })
    }

    /// Protect the worksheet with granular protection options
    #[napi]
    pub fn protect_with_options(&self, options: &RuscProtectionOptions) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.protect_with_options(options.get_options());
            Ok(())
        })
    }

    /// Protect the worksheet with a password and granular protection options
    #[napi]
    pub fn protect_with_password_and_options(
        &self,
        password: String,
        options: &RuscProtectionOptions,
    ) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.protect_with_password(&password);
            ws.protect_with_options(options.get_options());
            Ok(())
        })
    }

    /// Let users edit a range of a protected worksheet, optionally only with a
    /// password. Without a name the range is named "Range1", "Range2", etc.
    #[napi]
    pub fn unprotect_range(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        name: Option<String>,
        password: Option<String>,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        // `rust_xlsxwriter` takes an empty name or password as none.
        let name = name.unwrap_or_default();
        let password = password.unwrap_or_default();
        self.with_worksheet(|ws| {
            ws.unprotect_range_with_options(
                first_row, first_col, last_row, last_col, &name, &password,
            )
            .or_js_error("unprotect range")
        })
    }
}
