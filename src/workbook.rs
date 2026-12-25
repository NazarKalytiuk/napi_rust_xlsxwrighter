use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::CalculationMode;
#[cfg(target_os = "wasi")]
use rust_xlsxwriter::Workbook;
use std::sync::Arc;
#[cfg(target_os = "wasi")]
use std::sync::atomic::{AtomicBool, Ordering};

use crate::format::RuscFormat;
use crate::properties::RuscDocProperties;
use crate::save::{SaveTask, save_to_file, save_to_vec};
use crate::shared::SharedWorkbook;
use crate::worksheet::RuscWorksheet;

/// Workbook wrapper for Excel file creation
#[napi]
pub struct RuscWorkbook {
    pub(crate) workbook: Arc<SharedWorkbook>,
    /// Whether constant and low memory worksheets have a temporary directory;
    /// see `ensure_tempdir`.
    #[cfg(target_os = "wasi")]
    tempdir_set: AtomicBool,
}

impl Default for RuscWorkbook {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscWorkbook {
    /// Create a new workbook
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscWorkbook {
            workbook: Arc::new(SharedWorkbook::new()),
            #[cfg(target_os = "wasi")]
            tempdir_set: AtomicBool::new(false),
        }
    }

    /// rust_xlsxwriter puts the temporary files of constant and low memory
    /// worksheets in `std::env::temp_dir()` unless `set_tempdir()` chose a
    /// directory. On WASI that function panics, and a panic aborts the whole
    /// WebAssembly instance, so the workbook picks the directory itself the
    /// way std does on Unix: `$TMPDIR`, else `/tmp`. Where that directory
    /// cannot be used, for example in a browser, which has no file system,
    /// adding the worksheet fails with an error instead.
    #[cfg(target_os = "wasi")]
    fn ensure_tempdir(
        &self,
        wb: &mut Workbook,
    ) -> std::result::Result<(), rust_xlsxwriter::XlsxError> {
        if self.tempdir_set.load(Ordering::Acquire) {
            return Ok(());
        }
        let dir = std::env::var_os("TMPDIR")
            .filter(|dir| !dir.is_empty())
            .map_or_else(
                || std::path::PathBuf::from("/tmp"),
                std::path::PathBuf::from,
            );
        wb.set_tempdir(dir)?;
        self.tempdir_set.store(true, Ordering::Release);
        Ok(())
    }

    /// Add a new worksheet to the workbook and return a reference to it
    #[napi]
    pub fn add_worksheet(&self, name: Option<String>) -> Result<RuscWorksheet> {
        let workbook = Arc::clone(&self.workbook);
        let index = {
            let mut wb = workbook.lock()?;
            let worksheet = wb.add_worksheet();

            if let Some(n) = name {
                worksheet.set_name(&n).map_err(|e| {
                    Error::new(
                        Status::GenericFailure,
                        format!("Failed to set worksheet name: {}", e),
                    )
                })?;
            }

            wb.worksheets().len() - 1
        };

        Ok(RuscWorksheet {
            workbook,
            index,
            streams_rows: false,
        })
    }

    /// Add a new worksheet with constant memory mode to the workbook
    #[napi]
    pub fn add_worksheet_with_constant_memory(
        &self,
        name: Option<String>,
    ) -> Result<RuscWorksheet> {
        let workbook = Arc::clone(&self.workbook);
        let index = {
            let mut wb = workbook.lock()?;
            let add_error = |e: rust_xlsxwriter::XlsxError| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to add constant memory worksheet: {}", e),
                )
            };
            #[cfg(target_os = "wasi")]
            self.ensure_tempdir(&mut wb).map_err(add_error)?;
            let worksheet = wb.add_worksheet_with_constant_memory().map_err(add_error)?;

            if let Some(n) = name {
                worksheet.set_name(&n).map_err(|e| {
                    Error::new(
                        Status::GenericFailure,
                        format!("Failed to set worksheet name: {}", e),
                    )
                })?;
            }

            wb.worksheets().len() - 1
        };

        Ok(RuscWorksheet {
            workbook,
            index,
            streams_rows: true,
        })
    }

    /// Add a new worksheet with low memory mode to the workbook
    #[napi]
    pub fn add_worksheet_with_low_memory(&self, name: Option<String>) -> Result<RuscWorksheet> {
        let workbook = Arc::clone(&self.workbook);
        let index = {
            let mut wb = workbook.lock()?;
            let add_error = |e: rust_xlsxwriter::XlsxError| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to add low memory worksheet: {}", e),
                )
            };
            #[cfg(target_os = "wasi")]
            self.ensure_tempdir(&mut wb).map_err(add_error)?;
            let worksheet = wb.add_worksheet_with_low_memory().map_err(add_error)?;

            if let Some(n) = name {
                worksheet.set_name(&n).map_err(|e| {
                    Error::new(
                        Status::GenericFailure,
                        format!("Failed to set worksheet name: {}", e),
                    )
                })?;
            }

            wb.worksheets().len() - 1
        };

        Ok(RuscWorksheet {
            workbook,
            index,
            streams_rows: true,
        })
    }

    /// Set a custom temporary directory for constant memory mode
    #[napi]
    pub fn set_tempdir(&self, dir: String) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        wb.set_tempdir(&dir).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to set tempdir: {}", e),
            )
        })?;
        #[cfg(target_os = "wasi")]
        self.tempdir_set.store(true, Ordering::Release);
        Ok(())
    }
    /// Set the default workbook format and row/column dimensions in pixels.
    /// Must be called before adding worksheets.
    #[napi]
    pub fn set_default_format(
        &self,
        format: &RuscFormat,
        row_height: u32,
        column_width: u32,
    ) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        let format = format.to_format();
        wb.set_default_format(&format, row_height, column_width)
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to set default format: {}", e),
                )
            })?;
        Ok(())
    }

    /// Set the zip compression level of the xlsx container (1-9, default 6).
    /// Lower levels are faster, higher levels produce smaller files.
    #[napi]
    pub fn set_zip_compression_level(&self, level: u8) -> Result<()> {
        if !(1..=9).contains(&level) {
            return Err(Error::new(
                Status::GenericFailure,
                format!(
                    "Zip compression level must be between 1 and 9, got {}",
                    level
                ),
            ));
        }

        self.workbook.lock()?.set_zip_compression_level(level);
        Ok(())
    }

    /// Allow the xlsx file and the files inside it to exceed the 4 GB zip limit
    /// (ZIP64). Excel reads such files; some other readers don't support ZIP64.
    #[napi]
    pub fn use_zip_large_file(&self, enable: bool) -> Result<()> {
        self.workbook.lock()?.use_zip_large_file(enable);
        Ok(())
    }

    /// Set when Excel recalculates formulas: "automatic" (default), "manual",
    /// or "partial" (automatic except for data tables).
    #[napi]
    pub fn set_calculation_mode(&self, mode: String) -> Result<()> {
        let mode = match mode.as_str() {
            "automatic" => CalculationMode::Automatic,
            "manual" => CalculationMode::Manual,
            "partial" => CalculationMode::Partial,
            _ => {
                return Err(Error::new(
                    Status::InvalidArg,
                    format!("Invalid calculation mode: {}", mode),
                ));
            }
        };

        self.workbook.lock()?.set_calculation_mode(mode);
        Ok(())
    }

    /// Set the width of the worksheet tab bar as a percentage (0-100, default
    /// 60) of the space it shares with the horizontal scroll bar.
    #[napi]
    pub fn set_tab_ratio(&self, ratio: u8) -> Result<()> {
        if ratio > 100 {
            return Err(Error::new(
                Status::GenericFailure,
                format!("Tab ratio must be between 0 and 100, got {}", ratio),
            ));
        }

        self.workbook.lock()?.set_tab_ratio(ratio);
        Ok(())
    }

    /// Use the Excel 2023 Office theme with the Aptos default font.
    /// Must be called before adding worksheets.
    #[napi]
    pub fn use_excel_2023_theme(&self) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        wb.use_excel_2023_theme().map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to use Excel 2023 theme: {}", e),
            )
        })?;
        Ok(())
    }

    /// Load a custom theme from a .thmx, .xlsx, or theme XML file.
    #[napi]
    pub fn use_custom_theme(&self, path: String) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        wb.use_custom_theme(&path).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to use custom theme: {}", e),
            )
        })?;
        Ok(())
    }

    /// Save the workbook to a file
    #[napi]
    pub fn save(&self, filename: String) -> Result<()> {
        save_to_file(&mut *self.workbook.lock()?, &filename)
    }

    /// Save the workbook to a buffer
    #[napi]
    pub fn save_to_buffer(&self) -> Result<Buffer> {
        save_to_vec(&mut *self.workbook.lock()?).map(Buffer::from)
    }

    /// Save the workbook to a file on a worker thread. Until the promise
    /// settles, other calls on the workbook and its worksheets fail.
    #[napi(ts_return_type = "Promise<void>")]
    pub fn save_async(&self, filename: String) -> Result<AsyncTask<SaveTask<()>>> {
        let pending = self.workbook.begin_save()?;
        Ok(AsyncTask::new(SaveTask::new(pending, move |workbook| {
            save_to_file(workbook, &filename)
        })))
    }

    /// Save the workbook to a buffer on a worker thread. Until the promise
    /// settles, other calls on the workbook and its worksheets fail.
    #[napi(ts_return_type = "Promise<Buffer>")]
    pub fn save_to_buffer_async(&self) -> Result<AsyncTask<SaveTask<Vec<u8>>>> {
        let pending = self.workbook.begin_save()?;
        Ok(AsyncTask::new(SaveTask::new(pending, save_to_vec)))
    }

    /// Define a named range or formula
    ///
    /// # Arguments
    ///
    /// * `name` - The name for the range (e.g., "Sales" or "Sheet1!Sales" for local names)
    /// * `formula` - The formula or range (e.g., "=Sheet1!$A$1:$A$10" or "=SUM(A1:A10)")
    #[napi]
    pub fn define_name(&self, name: String, formula: String) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        wb.define_name(&name, &formula).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to define name: {}", e),
            )
        })?;
        Ok(())
    }

    /// Set the workbook to be opened in read-only recommended mode
    #[napi]
    pub fn read_only_recommended(&self) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        wb.read_only_recommended();
        Ok(())
    }

    /// Add a VBA macro file to the workbook
    ///
    /// # Arguments
    ///
    /// * `path` - Path to the vbaProject.bin file
    #[napi]
    pub fn add_vba_project(&self, path: String) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        wb.add_vba_project(&path).map_err(|e| {
            Error::new(
                Status::GenericFailure,
                format!("Failed to add VBA project: {}", e),
            )
        })?;
        Ok(())
    }

    /// Set document properties (metadata) for the workbook
    ///
    /// # Arguments
    ///
    /// * `properties` - DocProperties object with metadata
    #[napi]
    pub fn set_properties(&self, properties: &RuscDocProperties) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        wb.set_properties(properties.get_properties());
        Ok(())
    }
}
