//! The sheet tab and how the sheet is shown.

use napi::bindgen_prelude::*;
use napi_derive::napi;

use super::RuscWorksheet;
use crate::utility::{cell, range_cells};
use crate::utils::{OrJsError, invalid_arg, parse_color_or_default, whole_number};

#[napi]
impl RuscWorksheet {
    /// Freeze panes at the specified row and column
    #[napi]
    pub fn set_freeze_panes(&self, row: f64, col: f64) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.set_freeze_panes(row, col)
                // (0, 0) is the default: the first cell that isn't frozen. The
                // top cell of earlier panes may be frozen in these.
                .and_then(|ws| ws.set_freeze_panes_top_cell(0, 0))
                .or_js_error("set freeze panes")
        })?;
        self.state.freeze_cell.set((row, col));
        Ok(())
    }

    /// Set the first visible cell in the scrolling area of the frozen panes.
    /// Call it after `setFreezePanes`, which resets it.
    #[napi]
    pub fn set_freeze_panes_top_cell(&self, row: f64, col: f64) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let (freeze_row, freeze_col) = self.state.freeze_cell.get();
        if (freeze_row, freeze_col) == (0, 0) {
            return Err(Error::new(
                Status::GenericFailure,
                "The worksheet has no frozen panes: call setFreezePanes() first",
            ));
        }
        if row < freeze_row || col < freeze_col {
            return Err(invalid_arg(format!(
                "The top cell at row {row}, col {col} is in the frozen area: the scrolling area starts at row {freeze_row}, col {freeze_col}"
            )));
        }
        self.with_worksheet(|ws| {
            ws.set_freeze_panes_top_cell(row, col)
                .or_js_error("set freeze panes top cell")
        })
    }

    /// Show or hide the gridlines of the worksheet on screen
    #[napi]
    pub fn set_screen_gridlines(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_screen_gridlines(enable);
            Ok(())
        })
    }

    /// Set the worksheet tab color; `default` removes it
    #[napi]
    pub fn set_tab_color(&self, color: String) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_tab_color(parse_color_or_default(&color)?);
            Ok(())
        })
    }

    /// Hide or show the worksheet
    #[napi]
    pub fn set_hidden(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_hidden(enable);
            Ok(())
        })
    }

    /// Hide the worksheet so that only VBA can show it again, or show it
    #[napi]
    pub fn set_very_hidden(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_very_hidden(enable);
            Ok(())
        })
    }

    /// Make this the worksheet that is shown when the workbook is opened
    #[napi]
    pub fn set_active(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_active(enable);
            Ok(())
        })
    }

    /// Select the worksheet tab, which groups it with the active worksheet
    #[napi]
    pub fn set_selected(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_selected(enable);
            Ok(())
        })
    }

    /// Make this the leftmost worksheet tab that is visible in the tab bar
    #[napi]
    pub fn set_first_tab(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_first_tab(enable);
            Ok(())
        })
    }

    /// Show the worksheet from right to left, with column A on the right
    #[napi]
    pub fn set_right_to_left(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_right_to_left(enable);
            Ok(())
        })
    }

    /// Show the worksheet in normal view, the default
    #[napi]
    pub fn set_view_normal(&self) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_view_normal();
            Ok(())
        })
    }

    /// Show the worksheet in page layout view
    #[napi]
    pub fn set_view_page_layout(&self) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_view_page_layout();
            Ok(())
        })
    }

    /// Show the worksheet in page break preview
    #[napi]
    pub fn set_view_page_break_preview(&self) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_view_page_break_preview();
            Ok(())
        })
    }

    /// Set the worksheet zoom level (10-400)
    #[napi]
    pub fn set_zoom(&self, zoom: f64) -> Result<()> {
        let zoom = whole_number("Zoom", zoom, 10.0, 400.0)? as u16;
        self.with_worksheet(|ws| {
            ws.set_zoom(zoom);
            Ok(())
        })
    }

    /// Let Excel fit the chart of a chartsheet to the window
    #[napi]
    pub fn set_zoom_to_fit(&self, enable: bool) -> Result<()> {
        if !self.state.is_chartsheet {
            return Err(invalid_arg("Only a chartsheet can be zoomed to fit"));
        }
        self.with_worksheet(|ws| {
            ws.set_zoom_to_fit(enable);
            Ok(())
        })
    }

    /// Hide zero values in worksheet cells, the equivalent of turning off the
    /// Excel option "Show a zero in cells that have zero value"
    #[napi]
    pub fn set_hidden_zeroes(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_hidden_zeroes(enable);
            Ok(())
        })
    }

    /// Set the default cell selection when opening the worksheet
    #[napi]
    pub fn set_selection(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range_cells(first_row, first_col, last_row, last_col)?;
        self.with_worksheet(|ws| {
            ws.set_selection(first_row, first_col, last_row, last_col)
                .or_js_error("set selection")
        })
    }

    /// Set which cell appears in the top-left corner when opening the worksheet
    #[napi]
    pub fn set_top_left_cell(&self, row: f64, col: f64) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.set_top_left_cell(row, col)
                .or_js_error("set top left cell")
        })
    }
}
