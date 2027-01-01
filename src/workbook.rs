use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{CalculationMode, FontScheme, Format, Workbook, Worksheet, XlsxError};
use std::cell::RefCell;
use std::path::Path;
use std::rc::Rc;
use std::sync::Arc;
#[cfg(target_os = "wasi")]
use std::sync::atomic::{AtomicBool, Ordering};

use crate::format::RuscFormat;
use crate::properties::RuscDocProperties;
use crate::save::{SaveTask, save_to_file, save_to_vec};
use crate::shared::SharedWorkbook;
use crate::utility::check_sheet_name;
use crate::utils::{MAX_OBJECT_HEIGHT, invalid_arg, whole_number};
use crate::worksheet::{OrJsError, RuscWorksheet, SheetState};

/// The kind of a sheet that is added to a workbook.
#[derive(Clone, Copy, PartialEq)]
enum SheetKind {
    Worksheet,
    ConstantMemory,
    LowMemory,
    Chartsheet,
}

impl SheetKind {
    /// Names the sheet in errors, e.g. "Failed to add low memory worksheet".
    fn name(self) -> &'static str {
        match self {
            Self::Worksheet => "worksheet",
            Self::ConstantMemory => "constant memory worksheet",
            Self::LowMemory => "low memory worksheet",
            Self::Chartsheet => "chartsheet",
        }
    }
}

/// Checks that a file is a VBA project: an OLE compound file.
fn check_vba_project(path: &str) -> Result<()> {
    const SIGNATURE: [u8; 8] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
    if read_file("VBA project", path)?.starts_with(&SIGNATURE) {
        return Ok(());
    }
    Err(invalid_arg(format!(
        "The file '{path}' isn't a VBA project: extract xl/vbaProject.bin from an .xlsm file"
    )))
}

/// Checks that a file is the signature of a VBA project: a header that starts
/// with the size and the position of the signature, and the signature as DER.
/// The position counts from 8 bytes before the header.
fn check_vba_signature(path: &str) -> Result<()> {
    const DER_SEQUENCE: u8 = 0x30;
    let data = read_file("VBA signature", path)?;
    let number = |at: usize| {
        let bytes = data.get(at..at + 4)?.try_into().ok()?;
        usize::try_from(u32::from_le_bytes(bytes)).ok()
    };
    let signature = number(0).zip(number(4)).and_then(|(size, position)| {
        let start = position.checked_sub(8)?;
        data.get(start..start.checked_add(size)?)
    });
    if signature.is_some_and(|signature| signature.first() == Some(&DER_SEQUENCE)) {
        return Ok(());
    }
    Err(invalid_arg(format!(
        "The file '{path}' isn't a VBA signature: extract xl/vbaProjectSignature.bin from a signed .xlsm file"
    )))
}

/// Checks the default row height in pixels. With rows of no height,
/// `rust_xlsxwriter` would look for the end of an object forever.
pub(crate) fn default_row_height_pixels(height: f64) -> Result<u32> {
    whole_number("The default row height", height, 1.0, MAX_OBJECT_HEIGHT)
        .map(|height| height as u32)
}

/// Checks the default column width in pixels, which stands for a default font.
/// Returns it with the largest column width for that font, as in
/// `rust_xlsxwriter`.
fn default_column_width(width: f64) -> Result<(u32, u32)> {
    const WIDTHS: [(u32, u32); 10] = [
        (56, 1533),
        (64, 1790),
        (72, 2043),
        (80, 2300),
        (88, 2557),
        (96, 2810),
        (104, 3065),
        (120, 3323),
        (128, 3580),
        (136, 3830),
    ];
    WIDTHS
        .into_iter()
        .find(|(default, _)| f64::from(*default) == width)
        .ok_or_else(|| {
            invalid_arg(format!(
                "The default column width must be 56, 64, 72, 80, 88, 96, 104, 120, 128 or 136 pixels, got {width}"
            ))
        })
}

fn read_file(kind: &str, path: &str) -> Result<Vec<u8>> {
    std::fs::read(Path::new(path)).map_err(|e| {
        Error::new(
            Status::GenericFailure,
            format!("Failed to read the {kind} '{path}': {e}"),
        )
    })
}

/// Workbook wrapper for Excel file creation
#[napi]
pub struct RuscWorkbook {
    workbook: Arc<SharedWorkbook>,
    /// The state of each sheet, by its index.
    sheets: RefCell<Vec<Rc<SheetState>>>,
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
            sheets: RefCell::new(vec![]),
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

    fn add_sheet(&self, kind: SheetKind, name: Option<String>) -> Result<RuscWorksheet> {
        let index = {
            let mut wb = self.workbook.lock()?;
            // A sheet can't be removed again, so the name is checked first.
            if let Some(name) = &name {
                rust_xlsxwriter::utility::check_sheet_name(name)
                    .or_js_error("set worksheet name")?;
            }
            let sheet = self.new_sheet(&mut wb, kind).map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to add {}: {e}", kind.name()),
                )
            })?;
            if let Some(name) = name {
                sheet.set_name(name).or_js_error("set worksheet name")?;
            }
            wb.worksheets().len() - 1
        };
        if matches!(kind, SheetKind::ConstantMemory | SheetKind::LowMemory) {
            self.workbook.note_disk_worksheet(index);
        }
        Ok(self.sheet(index, kind == SheetKind::Chartsheet))
    }

    fn new_sheet<'a>(
        &self,
        wb: &'a mut Workbook,
        kind: SheetKind,
    ) -> std::result::Result<&'a mut Worksheet, XlsxError> {
        match kind {
            SheetKind::Worksheet => Ok(wb.add_worksheet()),
            SheetKind::Chartsheet => Ok(wb.add_chartsheet()),
            SheetKind::ConstantMemory => {
                #[cfg(target_os = "wasi")]
                self.ensure_tempdir(wb)?;
                wb.add_worksheet_with_constant_memory()
            }
            SheetKind::LowMemory => {
                #[cfg(target_os = "wasi")]
                self.ensure_tempdir(wb)?;
                wb.add_worksheet_with_low_memory()
            }
        }
    }

    /// The sheet at `index`, which exists in the workbook. Without a state yet
    /// it is a new chartsheet if `is_chartsheet`.
    fn sheet(&self, index: usize, is_chartsheet: bool) -> RuscWorksheet {
        let mut sheets = self.sheets.borrow_mut();
        // Saving an empty workbook adds a worksheet.
        while sheets.len() < index {
            sheets.push(Rc::new(SheetState::new(false)));
        }
        if sheets.len() == index {
            sheets.push(Rc::new(SheetState::new(is_chartsheet)));
        }
        RuscWorksheet::new(Arc::clone(&self.workbook), index, Rc::clone(&sheets[index]))
    }

    /// The position of a sheet, which is given by its position or name.
    fn sheet_index(&self, sheet: &Either<f64, String>) -> Result<usize> {
        let mut wb = self.workbook.lock()?;
        let sheets = wb.worksheets();
        match sheet {
            Either::A(index) => {
                let index = whole_number("The index of a sheet", *index, 0.0, f64::from(u32::MAX))?;
                Some(index as usize)
                    .filter(|index| *index < sheets.len())
                    .ok_or_else(|| {
                        invalid_arg(format!(
                            "The workbook has no sheet with the index {index}: it has {} sheets",
                            sheets.len()
                        ))
                    })
            }
            Either::B(name) => sheets
                .iter()
                .position(|sheet| sheet.name() == *name)
                .ok_or_else(|| {
                    invalid_arg(format!("The workbook has no sheet with the name '{name}'"))
                }),
        }
    }

    fn find_sheet(
        &self,
        sheet: Either<f64, String>,
        wants_chartsheet: bool,
    ) -> Result<RuscWorksheet> {
        let found = self.sheet(self.sheet_index(&sheet)?, false);
        if found.is_chartsheet() == wants_chartsheet {
            return Ok(found);
        }
        let name = found.name()?;
        Err(invalid_arg(if wants_chartsheet {
            format!("The sheet '{name}' is a worksheet, not a chartsheet")
        } else {
            format!("The sheet '{name}' is a chartsheet, not a worksheet")
        }))
    }

    /// Add a new worksheet to the workbook and return a reference to it
    #[napi]
    pub fn add_worksheet(&self, name: Option<String>) -> Result<RuscWorksheet> {
        self.add_sheet(SheetKind::Worksheet, name)
    }

    /// Add a new worksheet with constant memory mode to the workbook
    #[napi]
    pub fn add_worksheet_with_constant_memory(
        &self,
        name: Option<String>,
    ) -> Result<RuscWorksheet> {
        self.add_sheet(SheetKind::ConstantMemory, name)
    }

    /// Add a new worksheet with low memory mode to the workbook
    #[napi]
    pub fn add_worksheet_with_low_memory(&self, name: Option<String>) -> Result<RuscWorksheet> {
        self.add_sheet(SheetKind::LowMemory, name)
    }

    /// Add a new chartsheet to the workbook: a sheet that only has a chart,
    /// which `insertChart()` sets
    #[napi]
    pub fn add_chartsheet(&self, name: Option<String>) -> Result<RuscWorksheet> {
        if let Some(name) = &name {
            check_sheet_name(name.clone())?;
        }
        self.add_sheet(SheetKind::Chartsheet, name)
    }

    /// The worksheets and chartsheets, in the order of their tabs
    #[napi]
    pub fn worksheets(&self) -> Result<Vec<RuscWorksheet>> {
        let count = self.workbook.lock()?.worksheets().len();
        Ok((0..count).map(|index| self.sheet(index, false)).collect())
    }

    /// Get a worksheet by its position, from 0
    #[napi]
    pub fn worksheet_from_index(&self, index: f64) -> Result<RuscWorksheet> {
        self.find_sheet(Either::A(index), false)
    }

    /// Get a worksheet by its name
    #[napi]
    pub fn worksheet_from_name(&self, name: String) -> Result<RuscWorksheet> {
        self.find_sheet(Either::B(name), false)
    }

    /// Get a chartsheet by its position among all sheets, from 0
    #[napi]
    pub fn chartsheet_from_index(&self, index: f64) -> Result<RuscWorksheet> {
        self.find_sheet(Either::A(index), true)
    }

    /// Get a chartsheet by its name
    #[napi]
    pub fn chartsheet_from_name(&self, name: String) -> Result<RuscWorksheet> {
        self.find_sheet(Either::B(name), true)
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
        row_height: f64,
        column_width: f64,
    ) -> Result<()> {
        let row_height = default_row_height_pixels(row_height)?;
        let (column_width, max_column_width) = default_column_width(column_width)?;
        let mut wb = self.workbook.lock()?;
        let format = format.to_format();
        wb.set_default_format(&format, row_height, column_width)
            .map_err(|e| {
                Error::new(
                    Status::GenericFailure,
                    format!("Failed to set default format: {}", e),
                )
            })?;
        self.workbook.note_default_format(format, max_column_width);
        Ok(())
    }

    /// Set the zip compression level of the xlsx container (1-9, default 6).
    /// Lower levels are faster, higher levels produce smaller files.
    #[napi]
    pub fn set_zip_compression_level(&self, level: f64) -> Result<()> {
        let level = whole_number("Zip compression level", level, 1.0, 9.0)? as u8;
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
    pub fn set_tab_ratio(&self, ratio: f64) -> Result<()> {
        let ratio = whole_number("Tab ratio", ratio, 0.0, 100.0)? as u8;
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
        // The default format that `rust_xlsxwriter` has for the theme.
        let format = Format::new()
            .set_font_name("Aptos Narrow")
            .set_font_size(11)
            .set_font_scheme(FontScheme::Body);
        self.workbook.note_default_format(Arc::new(format), 1790);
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
        self.workbook
            .save(|workbook| save_to_file(workbook, &filename))
    }

    /// Save the workbook to a buffer
    #[napi]
    pub fn save_to_buffer(&self) -> Result<Buffer> {
        self.workbook.save(save_to_vec).map(Buffer::from)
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

    /// Add a signed VBA project to the workbook
    ///
    /// # Arguments
    ///
    /// * `project` - Path to the vbaProject.bin file
    /// * `signature` - Path to the vbaProjectSignature.bin file
    #[napi]
    pub fn add_vba_project_with_signature(&self, project: String, signature: String) -> Result<()> {
        // `rust_xlsxwriter` takes any files, and keeps the project if it can't
        // read the signature.
        check_vba_project(&project)?;
        check_vba_signature(&signature)?;
        self.workbook
            .lock()?
            .add_vba_project_with_signature(&project, &signature)
            .or_js_error("add VBA project with signature")
    }

    /// Set the name that VBA macros use for the workbook
    #[napi]
    pub fn set_vba_name(&self, name: String) -> Result<()> {
        self.workbook
            .lock()?
            .set_vba_name(name)
            .map(drop)
            .map_err(|e| invalid_arg(format!("Failed to set VBA name: {e}")))
    }

    /// Add a file that customizes the ribbon
    ///
    /// # Arguments
    ///
    /// * `path` - Path to the custom UI XML file
    #[napi]
    pub fn add_custom_ui(&self, path: String) -> Result<()> {
        self.workbook
            .lock()?
            .add_custom_ui(&path)
            .map(drop)
            .map_err(|e| {
                let status = match e {
                    XlsxError::CustomUiError(_) => Status::InvalidArg,
                    _ => Status::GenericFailure,
                };
                Error::new(status, format!("Failed to add custom UI: {e}"))
            })
    }

    /// Set document properties (metadata) for the workbook
    ///
    /// # Arguments
    ///
    /// * `properties` - DocProperties object with metadata
    #[napi]
    pub fn set_properties(&self, properties: &RuscDocProperties) -> Result<()> {
        let mut wb = self.workbook.lock()?;
        wb.set_properties(&properties.to_properties());
        Ok(())
    }
}
