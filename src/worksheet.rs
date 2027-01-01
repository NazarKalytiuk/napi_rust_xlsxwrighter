//! The worksheet class. Its state and what its methods share is here; the methods are
//! in the submodules, by topic.

mod cells;
mod conditional_format;
mod data;
mod objects;
mod page_setup;
mod protection;
mod rows_columns;
mod view;

use napi::bindgen_prelude::*;
use napi_derive::napi;
use std::cell::{Cell, RefCell};
use std::collections::HashSet;
use std::rc::Rc;
use std::sync::Arc;

use crate::header_footer::HeaderFooter;
use crate::shared::SharedWorkbook;
use crate::utils::{OrJsError, failed_to};

use objects::DrawingObjects;

/// What this package has to remember of a sheet, because `rust_xlsxwriter` has no
/// getter for it. All `RuscWorksheet`s of a sheet share it.
pub(crate) struct SheetState {
    /// The cell of the last `setFreezePanes()` call, `(0, 0)` without panes.
    freeze_cell: Cell<(u32, u16)>,
    header: RefCell<HeaderFooter>,
    footer: RefCell<HeaderFooter>,
    /// Whether `filterAutomaticOff()` was called.
    filter_automatic_off: Cell<bool>,
    /// The number of saves before the first filter condition that hides rows
    /// automatically was set; `None` without such a condition.
    hides_rows_after_saves: Cell<Option<u32>>,
    /// The cells that pivot tables are known to have: a column with the first and
    /// the last row.
    pivot_table_cells: RefCell<Vec<(u16, u32, u32)>>,
    objects: RefCell<DrawingObjects>,
    /// The cells with a formula. They stay empty in constant and low memory mode,
    /// where the result of a written formula can't be set.
    formula_cells: RefCell<HashSet<(u32, u16)>>,
    blank_numbers: Cell<BlankNumbers>,
    is_chartsheet: bool,
}

/// The numbers without a place in a file that are written as an empty string,
/// which leaves a cell alone unless there is a format.
#[derive(Clone, Copy, Default)]
struct BlankNumbers {
    nan: bool,
    infinity: bool,
    neg_infinity: bool,
}

impl BlankNumbers {
    fn contains(self, number: f64) -> bool {
        self.nan && number.is_nan()
            || self.infinity && number == f64::INFINITY
            || self.neg_infinity && number == f64::NEG_INFINITY
    }
}

impl SheetState {
    pub(crate) fn new(is_chartsheet: bool) -> Self {
        Self {
            freeze_cell: Cell::new((0, 0)),
            header: RefCell::new(HeaderFooter::new("header")),
            footer: RefCell::new(HeaderFooter::new("footer")),
            filter_automatic_off: Cell::new(false),
            hides_rows_after_saves: Cell::new(None),
            pivot_table_cells: RefCell::new(vec![]),
            objects: RefCell::default(),
            formula_cells: RefCell::default(),
            blank_numbers: Cell::default(),
            is_chartsheet,
        }
    }
}

/// Worksheet wrapper for Excel sheet manipulation. It is also the one of a
/// chartsheet, which has only a part of the methods in the public API.
#[napi]
pub struct RuscWorksheet {
    workbook: Arc<SharedWorkbook>,
    index: usize,
    state: Rc<SheetState>,
}

impl RuscWorksheet {
    pub(crate) fn new(workbook: Arc<SharedWorkbook>, index: usize, state: Rc<SheetState>) -> Self {
        Self {
            workbook,
            index,
            state,
        }
    }

    /// Whether rows are written to disk as they are completed, in constant and
    /// low memory mode.
    fn writes_rows_to_disk(&self) -> bool {
        self.workbook.is_disk_worksheet(self.index)
    }

    /// Takes note of a cell that got a formula.
    fn note_formula(&self, row: u32, col: u16) {
        if !self.writes_rows_to_disk() {
            self.state.formula_cells.borrow_mut().insert((row, col));
        }
    }

    /// Takes note of a cell whose content was replaced or removed.
    fn note_no_formula(&self, row: u32, col: u16) {
        let mut cells = self.state.formula_cells.borrow_mut();
        if !cells.is_empty() {
            cells.remove(&(row, col));
        }
    }

    /// Takes note of cells whose content was replaced.
    fn note_no_formulas(&self, (first_row, first_col, last_row, last_col): (u32, u16, u32, u16)) {
        let mut cells = self.state.formula_cells.borrow_mut();
        let rows = first_row..=last_row;
        let cols = first_col..=last_col;
        // Goes through the range or the formulas, whichever are fewer.
        if rows.clone().count().saturating_mul(cols.len()) > cells.len() {
            cells.retain(|(row, col)| !rows.contains(row) || !cols.contains(col));
        } else {
            for row in rows {
                for col in cols.clone() {
                    cells.remove(&(row, col));
                }
            }
        }
    }

    /// Takes note of an array formula, which is in the first cell of its range.
    /// The others get a number.
    fn note_array_formula(&self, range: (u32, u16, u32, u16)) {
        self.note_no_formulas(range);
        self.note_formula(range.0, range.1);
    }

    /// Runs `f` on this worksheet while holding the workbook lock.
    fn with_worksheet<T>(
        &self,
        f: impl FnOnce(&mut rust_xlsxwriter::Worksheet) -> Result<T>,
    ) -> Result<T> {
        let mut wb = self.workbook.lock()?;
        let ws = wb
            .worksheet_from_index(self.index)
            .map_err(failed_to("get worksheet"))?;
        f(ws)
    }
}

#[napi]
impl RuscWorksheet {
    /// The position of the sheet in the workbook, from 0
    #[napi]
    pub fn index(&self) -> u32 {
        self.index as u32
    }

    /// Whether the sheet is a chartsheet
    #[napi]
    pub fn is_chartsheet(&self) -> bool {
        self.state.is_chartsheet
    }

    /// Set the name of the worksheet
    #[napi]
    pub fn set_name(&self, name: String) -> Result<()> {
        self.with_worksheet(|ws| ws.set_name(&name).or_js_error("set worksheet name"))
    }

    /// The name of the worksheet
    #[napi]
    pub fn name(&self) -> Result<String> {
        self.with_worksheet(|ws| Ok(ws.name()))
    }

    /// Set the name that VBA macros use for the worksheet
    #[napi]
    pub fn set_vba_name(&self, name: String) -> Result<()> {
        self.with_worksheet(|ws| ws.set_vba_name(name).or_js_error("set VBA name"))
    }

    /// Write the `x14ac` row attributes of Excel 2010 and later
    #[napi]
    pub fn use_x14_extensions(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.use_x14_extensions(enable);
            Ok(())
        })
    }
}
