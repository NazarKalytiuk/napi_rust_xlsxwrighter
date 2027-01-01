//! Notes, charts, images, sparklines, buttons and shapes.

use napi::bindgen_prelude::*;
use napi_derive::napi;
use std::collections::HashSet;

use super::RuscWorksheet;
use crate::button::RuscButton;
use crate::chart::RuscChart;
use crate::format::RuscFormat;
use crate::image::RuscImage;
use crate::note::RuscNote;
use crate::shape::RuscShape;
use crate::sparkline::RuscSparkline;
use crate::utility::{cell, offsets, range};
use crate::utils::{OrJsError, invalid_arg};

/// The row, the column and the offsets of an object. Another object of the same kind
/// at the same position replaces it.
pub(super) type Position = (u32, u16, u32, u32);

/// The objects of a sheet that matter for the links of shapes: `rust_xlsxwriter` gives
/// these links the id of another object if the sheet has more than one chart.
#[derive(Default)]
pub(super) struct DrawingObjects {
    charts: HashSet<Position>,
    linked_shapes: HashSet<Position>,
}

impl DrawingObjects {
    fn check_new_chart(&self, position: Position) -> Result<()> {
        let is_new = !self.charts.contains(&position);
        Self::check(
            self.charts.len() + usize::from(is_new),
            self.linked_shapes.len(),
        )
    }

    fn check_new_linked_shape(&self) -> Result<()> {
        Self::check(self.charts.len(), self.linked_shapes.len() + 1)
    }

    fn check(charts: usize, linked_shapes: usize) -> Result<()> {
        if charts > 1 && linked_shapes > 0 {
            return Err(invalid_arg(
                "A worksheet that has a shape with a URL can only have one chart",
            ));
        }
        Ok(())
    }
}

#[napi]
impl RuscWorksheet {
    /// Insert a note (post-it style comment) to a cell
    #[napi]
    pub fn insert_note(&self, row: f64, col: f64, note: &RuscNote) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.insert_note(row, col, note.get_note())
                .or_js_error("insert note")
        })
    }

    /// Set the default author name for all notes in the worksheet
    #[napi]
    pub fn set_default_note_author(&self, name: String) -> Result<()> {
        if name.chars().count() > 52 {
            return Err(invalid_arg(
                "Author name must be less than 52 characters".to_string(),
            ));
        }

        self.with_worksheet(|ws| {
            ws.set_default_note_author(&name);
            Ok(())
        })
    }

    /// Show all notes of the worksheet, except those hidden with
    /// `setVisible(false)`
    #[napi]
    pub fn show_all_notes(&self, enable: bool) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.show_all_notes(enable);
            Ok(())
        })
    }

    /// Insert a chart at the specified cell position
    #[napi]
    pub fn insert_chart(&self, row: f64, col: f64, chart: &RuscChart) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.place_chart("insert chart", chart, (row, col, 0, 0))
    }

    /// Insert a chart at the specified cell position with pixel offsets
    #[napi]
    pub fn insert_chart_with_offset(
        &self,
        row: f64,
        col: f64,
        chart: &RuscChart,
        x_offset: f64,
        y_offset: f64,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let (x_offset, y_offset) = offsets(x_offset, y_offset)?;
        self.place_chart(
            "insert chart with offset",
            chart,
            (row, col, x_offset, y_offset),
        )
    }

    /// Insert an image at the specified cell position
    #[napi]
    pub fn insert_image(&self, row: f64, col: f64, image: &RuscImage) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.insert_image(row, col, image.get_image())
                .or_js_error("insert image")
        })
    }

    /// Insert an image at the specified cell position with pixel offsets
    #[napi]
    pub fn insert_image_with_offset(
        &self,
        row: f64,
        col: f64,
        image: &RuscImage,
        x_offset: f64,
        y_offset: f64,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let (x_offset, y_offset) = offsets(x_offset, y_offset)?;
        self.with_worksheet(|ws| {
            ws.insert_image_with_offset(row, col, image.get_image(), x_offset, y_offset)
                .or_js_error("insert image with offset")
        })
    }

    /// Insert an image that fits to a cell
    #[napi]
    pub fn insert_image_fit_to_cell(
        &self,
        row: f64,
        col: f64,
        image: &RuscImage,
        keep_aspect_ratio: bool,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.insert_image_fit_to_cell(row, col, image.get_image(), keep_aspect_ratio)
                .or_js_error("insert fitted image")
        })
    }

    /// Insert an image scaled proportionally and centered within a cell.
    #[napi]
    pub fn insert_image_fit_to_cell_centered(
        &self,
        row: f64,
        col: f64,
        image: &RuscImage,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.insert_image_fit_to_cell_centered(row, col, image.get_image())
                .or_js_error("insert centered fitted image")
        })
    }

    /// Embed an image in a cell, scaled to the size of the cell
    #[napi]
    pub fn embed_image(
        &self,
        row: f64,
        col: f64,
        image: &RuscImage,
        format: Option<&RuscFormat>,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            match format {
                Some(format) => {
                    ws.embed_image_with_format(row, col, image.get_image(), &format.to_format())
                }
                None => ws.embed_image(row, col, image.get_image()),
            }
            .or_js_error("embed image")
        })?;
        self.note_no_formula(row, col);
        Ok(())
    }

    /// Set an image as the background of the worksheet
    #[napi]
    pub fn insert_background_image(&self, image: &RuscImage) -> Result<()> {
        self.with_worksheet(|ws| {
            ws.insert_background_image(image.get_image());
            Ok(())
        })
    }

    /// Add a sparkline to a single cell
    #[napi]
    pub fn add_sparkline(&self, row: f64, col: f64, sparkline: &RuscSparkline) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            let sparkline = sparkline.for_worksheet(&ws.name());
            ws.add_sparkline(row, col, &sparkline)
                .or_js_error("add sparkline")
        })
    }

    /// Add a sparkline group to a range of cells
    #[napi]
    pub fn add_sparkline_group(
        &self,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
        sparkline: &RuscSparkline,
    ) -> Result<()> {
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        self.with_worksheet(|ws| {
            let sparkline = sparkline.for_worksheet(&ws.name());
            ws.add_sparkline_group(first_row, first_col, last_row, last_col, &sparkline)
                .or_js_error("add sparkline group")
        })
    }

    /// Insert a button at the specified cell position
    #[napi]
    pub fn insert_button(&self, row: f64, col: f64, button: &RuscButton) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.with_worksheet(|ws| {
            ws.insert_button(row, col, button.get_button())
                .or_js_error("insert button")
        })
    }

    /// Insert a button at the specified cell position with pixel offsets
    #[napi]
    pub fn insert_button_with_offset(
        &self,
        row: f64,
        col: f64,
        button: &RuscButton,
        x_offset: f64,
        y_offset: f64,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let (x_offset, y_offset) = offsets(x_offset, y_offset)?;
        self.with_worksheet(|ws| {
            ws.insert_button_with_offset(row, col, button.get_button(), x_offset, y_offset)
                .or_js_error("insert button with offset")
        })
    }

    /// Insert a shape (textbox) at the specified cell position
    #[napi]
    pub fn insert_shape(&self, row: f64, col: f64, shape: &RuscShape) -> Result<()> {
        let (row, col) = cell(row, col)?;
        self.place_shape("insert shape", shape, (row, col, 0, 0))
    }

    /// Insert a shape (textbox) at the specified cell position with pixel offsets
    #[napi]
    pub fn insert_shape_with_offset(
        &self,
        row: f64,
        col: f64,
        shape: &RuscShape,
        x_offset: f64,
        y_offset: f64,
    ) -> Result<()> {
        let (row, col) = cell(row, col)?;
        let (x_offset, y_offset) = offsets(x_offset, y_offset)?;
        self.place_shape(
            "insert shape with offset",
            shape,
            (row, col, x_offset, y_offset),
        )
    }
}

impl RuscWorksheet {
    fn place_chart(&self, action: &str, chart: &RuscChart, position: Position) -> Result<()> {
        let (row, col, x_offset, y_offset) = position;
        let chart = chart.checked()?;
        let mut objects = self.state.objects.borrow_mut();
        objects.check_new_chart(position)?;
        self.with_worksheet(|ws| {
            ws.insert_chart_with_offset(row, col, chart, x_offset, y_offset)
                .or_js_error(action)
        })?;
        objects.charts.insert(position);
        Ok(())
    }

    fn place_shape(&self, action: &str, shape: &RuscShape, position: Position) -> Result<()> {
        let (row, col, x_offset, y_offset) = position;
        let mut objects = self.state.objects.borrow_mut();
        if shape.has_url() {
            objects.check_new_linked_shape()?;
        }
        self.with_worksheet(|ws| {
            ws.insert_shape_with_offset(row, col, shape.get_shape(), x_offset, y_offset)
                .or_js_error(action)
        })?;
        if shape.has_url() {
            objects.linked_shapes.insert(position);
        } else {
            objects.linked_shapes.remove(&position);
        }
        Ok(())
    }
}
