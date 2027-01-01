//! Page setup and printing.

use napi::bindgen_prelude::*;
use napi_derive::napi;

use super::RuscWorksheet;
use crate::header_footer::Section;
use crate::image::RuscImage;
use crate::utility::{col_range, range, row_range};
use crate::utils::{OrJsError, invalid_arg, non_negative_number, whole_number};

/// Checks the rows or columns to break pages at. `rust_xlsxwriter` ignores an
/// empty list and a break at 0, and panics if 0 is the only break.
fn page_breaks(breaks: &[f64], max: u32) -> Result<Vec<u32>> {
    if breaks.is_empty() {
        return Err(invalid_arg("Page breaks must have at least one break"));
    }
    breaks
        .iter()
        .map(|&page_break| {
            if page_break.fract() == 0.0 && (1.0..=f64::from(max)).contains(&page_break) {
                // Lossless: a whole number in the range of `u32`.
                Ok(page_break as u32)
            } else {
                Err(invalid_arg(format!(
                    "Page breaks must be whole numbers from 1 to {max}, got {page_break}"
                )))
            }
        })
        .collect()
}

#[napi]
impl RuscWorksheet {
    /// Set page margins (in inches); -1 keeps a margin as it is
    #[napi]
    pub fn set_margins(
        &self,
        left: f64,
        right: f64,
        top: f64,
        bottom: f64,
        header: f64,
        footer: f64,
    ) -> Result<()> {
        // `rust_xlsxwriter` keeps a margin for which it gets -1, and also for any other
        // negative number, which is a mistake.
        for (name, margin) in [
            ("left", left),
            ("right", right),
            ("top", top),
            ("bottom", bottom),
            ("header", header),
            ("footer", footer),
        ] {
            if margin != -1.0 {
                non_negative_number(&format!("The {name} margin"), margin)?;
            }
        }
        self.with_worksheet(|ws| {
            ws.set_margins(left, right, top, bottom, header, footer);
            Ok(())
        })
    }

    /// Set page orientation to portrait
    #[napi]
    pub fn set_portrait(&self) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_portrait();
            Ok(())
        })
    }

    /// Set page orientation to landscape
    #[napi]
    pub fn set_landscape(&self) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_landscape();
            Ok(())
        })
    }

    /// Set paper size (1=Letter, 9=A4, etc.)
    #[napi]
    pub fn set_paper_size(&self, paper_size: f64) -> Result<()> {
        let paper_size = whole_number("The paper size", paper_size, 0.0, f64::from(u8::MAX))? as u8;
        self.with_worksheet(|ws| {
            ws.set_paper_size(paper_size);
            Ok(())
        })
    }

    /// Set header text
    #[napi]
    pub fn set_header(&self, header: String) -> Result<()> {
        self.with_worksheet(|ws| {
            self.state.header.borrow_mut().set_text(&header)?;
            ws.set_header(header);
            Ok(())
        })
    }

    /// Set an image in a section of the header: 'left', 'center' or 'right'.
    /// The header text needs a `&[Picture]` or `&G` in the section, so call
    /// `setHeader` first.
    #[napi]
    pub fn set_header_image(&self, image: &RuscImage, position: String) -> Result<()> {
        let section = Section::parse(&position)?;
        self.with_worksheet(|ws| {
            self.state
                .header
                .borrow_mut()
                .set_image(section, |position| {
                    ws.set_header_image(image.get_image(), position)
                })
        })
    }

    /// Set footer text
    #[napi]
    pub fn set_footer(&self, footer: String) -> Result<()> {
        self.with_worksheet(|ws| {
            self.state.footer.borrow_mut().set_text(&footer)?;
            ws.set_footer(footer);
            Ok(())
        })
    }

    /// Set an image in a section of the footer: 'left', 'center' or 'right'.
    /// The footer text needs a `&[Picture]` or `&G` in the section, so call
    /// `setFooter` first.
    #[napi]
    pub fn set_footer_image(&self, image: &RuscImage, position: String) -> Result<()> {
        let section = Section::parse(&position)?;
        self.with_worksheet(|ws| {
            self.state
                .footer
                .borrow_mut()
                .set_image(section, |position| {
                    ws.set_footer_image(image.get_image(), position)
                })
        })
    }

    /// Set print area
    #[napi]
    pub fn set_print_area(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        self.with_worksheet(|ws| {
            ws.set_print_area(first_row, first_col, last_row, last_col)
                .or_js_error("set print area")
        })
    }

    /// Set print gridlines
    #[napi]
    pub fn set_print_gridlines(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_print_gridlines(enable);
            Ok(())
        })
    }

    /// Center content horizontally on the page when printing
    #[napi]
    pub fn set_print_center_horizontally(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_print_center_horizontally(enable);
            Ok(())
        })
    }

    /// Center content vertically on the page when printing
    #[napi]
    pub fn set_print_center_vertically(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_print_center_vertically(enable);
            Ok(())
        })
    }

    /// Fit worksheet to N pages wide by M pages tall when printing
    #[napi]
    pub fn set_print_fit_to_pages(&self, width: f64, height: f64) -> Result<()> {
        let max = f64::from(u16::MAX);
        let width = whole_number("The number of pages wide", width, 0.0, max)? as u16;
        let height = whole_number("The number of pages tall", height, 0.0, max)? as u16;
        self.with_worksheet(|ws| {
            ws.set_print_fit_to_pages(width, height);
            Ok(())
        })
    }

    /// Set print scale as a percentage (10-400)
    #[napi]
    pub fn set_print_scale(&self, scale: f64) -> Result<()> {
        let scale = whole_number("The print scale", scale, 10.0, 400.0)? as u16;
        self.with_worksheet(|ws| {
            ws.set_print_scale(scale);
            Ok(())
        })
    }

    /// Set the first page number for printing
    #[napi]
    pub fn set_print_first_page_number(&self, page_number: f64) -> Result<()> {
        let page_number = whole_number(
            "The first page number",
            page_number,
            0.0,
            f64::from(u16::MAX),
        )? as u16;
        self.with_worksheet(|ws| {
            ws.set_print_first_page_number(page_number);
            Ok(())
        })
    }

    /// Enable/disable black and white printing
    #[napi]
    pub fn set_print_black_and_white(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_print_black_and_white(enable);
            Ok(())
        })
    }

    /// Enable/disable draft quality printing
    #[napi]
    pub fn set_print_draft(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_print_draft(enable);
            Ok(())
        })
    }

    /// Enable/disable printing of row and column headings
    #[napi]
    pub fn set_print_headings(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_print_headings(enable);
            Ok(())
        })
    }

    /// Repeat rows at the top of each printed page
    #[napi]
    pub fn set_repeat_rows(&self, first_row: f64, last_row: f64) -> Result<()> {
        let (first_row, last_row) = row_range(first_row, last_row)?;
        self.with_worksheet(|ws| {
            ws.set_repeat_rows(first_row, last_row)
                .or_js_error("set repeat rows")
        })
    }

    /// Repeat columns at the left of each printed page
    #[napi]
    pub fn set_repeat_columns(&self, first_col: f64, last_col: f64) -> Result<()> {
        let (first_col, last_col) = col_range(first_col, last_col)?;
        self.with_worksheet(|ws| {
            ws.set_repeat_columns(first_col, last_col)
                .or_js_error("set repeat columns")
        })
    }

    /// Set the rows to start a new printed page at, in place of earlier ones
    #[napi]
    pub fn set_page_breaks(&self, rows: Vec<f64>) -> Result<()> {
        let breaks = page_breaks(&rows, 1_048_575)?;
        self.with_worksheet(|ws| ws.set_page_breaks(&breaks).or_js_error("set page breaks"))
    }

    /// Set the columns to start a new printed page at, in place of earlier ones
    #[napi]
    pub fn set_vertical_page_breaks(&self, cols: Vec<f64>) -> Result<()> {
        let breaks = page_breaks(&cols, 16_383)?;
        self.with_worksheet(|ws| {
            ws.set_vertical_page_breaks(&breaks)
                .or_js_error("set vertical page breaks")
        })
    }

    /// Set the order of printed pages: `true`, the default, is down then over and
    /// `false` is over then down
    #[napi]
    pub fn set_page_order(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_page_order(enable);
            Ok(())
        })
    }

    /// Scale header and footer with document
    #[napi]
    pub fn set_header_footer_scale_with_doc(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_header_footer_scale_with_doc(enable);
            Ok(())
        })
    }

    /// Align header and footer with page margins
    #[napi]
    pub fn set_header_footer_align_with_page(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.set_header_footer_align_with_page(enable);
            Ok(())
        })
    }
}
