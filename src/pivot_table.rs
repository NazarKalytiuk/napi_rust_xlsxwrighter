//! Pivot tables.
//!
//! `rust_xlsxwriter` checks most settings only when a pivot table is added to a
//! worksheet or when the workbook is saved. Here they are checked as soon as
//! what they depend on is known. What is left for saving are the cells of the
//! header row, which can't be read back before.

use std::collections::HashSet;

use napi::bindgen_prelude::*;
use napi_derive::napi;
use rust_xlsxwriter::{
    PivotTable, PivotTableFunction, PivotTableLayout, PivotTableStyle, PivotTableValueField,
};

use crate::drawing::{FromName, impl_from_name};
use crate::sheet_range::SheetRange;
use crate::utility::{check_sheet_name, range};
use crate::utils::{MAX_COLS, MAX_ROWS, invalid_arg};

impl_from_name!([PivotTableFunction], {
    "sum" => Sum,
    "count" => Count,
    "average" => Average,
    "max" => Max,
    "min" => Min,
    "product" => Product,
    "countNumbers" => CountNumbers,
    "stdDev" => StdDev,
    "stdDevP" => StdDevP,
    "var" => Var,
    "varP" => VarP,
});

impl_from_name!([PivotTableLayout], {
    "compact" => Compact,
    "outline" => Outline,
    "tabular" => Tabular,
});

impl_from_name!([PivotTableStyle], {
    "none" => None,
    "light1" => Light1,
    "light2" => Light2,
    "light3" => Light3,
    "light4" => Light4,
    "light5" => Light5,
    "light6" => Light6,
    "light7" => Light7,
    "light8" => Light8,
    "light9" => Light9,
    "light10" => Light10,
    "light11" => Light11,
    "light12" => Light12,
    "light13" => Light13,
    "light14" => Light14,
    "light15" => Light15,
    "light16" => Light16,
    "light17" => Light17,
    "light18" => Light18,
    "light19" => Light19,
    "light20" => Light20,
    "light21" => Light21,
    "light22" => Light22,
    "light23" => Light23,
    "light24" => Light24,
    "light25" => Light25,
    "light26" => Light26,
    "light27" => Light27,
    "light28" => Light28,
    "medium1" => Medium1,
    "medium2" => Medium2,
    "medium3" => Medium3,
    "medium4" => Medium4,
    "medium5" => Medium5,
    "medium6" => Medium6,
    "medium7" => Medium7,
    "medium8" => Medium8,
    "medium9" => Medium9,
    "medium10" => Medium10,
    "medium11" => Medium11,
    "medium12" => Medium12,
    "medium13" => Medium13,
    "medium14" => Medium14,
    "medium15" => Medium15,
    "medium16" => Medium16,
    "medium17" => Medium17,
    "medium18" => Medium18,
    "medium19" => Medium19,
    "medium20" => Medium20,
    "medium21" => Medium21,
    "medium22" => Medium22,
    "medium23" => Medium23,
    "medium24" => Medium24,
    "medium25" => Medium25,
    "medium26" => Medium26,
    "medium27" => Medium27,
    "medium28" => Medium28,
    "dark1" => Dark1,
    "dark2" => Dark2,
    "dark3" => Dark3,
    "dark4" => Dark4,
    "dark5" => Dark5,
    "dark6" => Dark6,
    "dark7" => Dark7,
    "dark8" => Dark8,
    "dark9" => Dark9,
    "dark10" => Dark10,
    "dark11" => Dark11,
    "dark12" => Dark12,
    "dark13" => Dark13,
    "dark14" => Dark14,
    "dark15" => Dark15,
    "dark16" => Dark16,
    "dark17" => Dark17,
    "dark18" => Dark18,
    "dark19" => Dark19,
    "dark20" => Dark20,
    "dark21" => Dark21,
    "dark22" => Dark22,
    "dark23" => Dark23,
    "dark24" => Dark24,
    "dark25" => Dark25,
    "dark26" => Dark26,
    "dark27" => Dark27,
    "dark28" => Dark28,
});

/// Whether two names are the same for Excel, which ignores the case.
fn is_same_name(a: &str, b: &str) -> bool {
    a.to_lowercase() == b.to_lowercase()
}

/// Checks that a field name isn't empty, as that of a header can't be.
fn check_field_name(name: &str) -> Result<()> {
    if name.is_empty() {
        return Err(invalid_arg(
            "The name of a pivot table field must not be empty",
        ));
    }
    Ok(())
}

/// A field whose values a pivot table summarizes.
#[napi]
#[derive(Clone)]
pub struct RuscPivotTableValueField {
    field: String,
    function: PivotTableFunction,
    custom_name: Option<String>,
    num_format: Option<String>,
}

#[napi]
impl RuscPivotTableValueField {
    /// Create a value field that sums the source column with the header `field`
    #[napi(constructor)]
    pub fn new(field: String) -> Result<Self> {
        check_field_name(&field)?;
        Ok(RuscPivotTableValueField {
            field,
            function: PivotTableFunction::Sum,
            custom_name: None,
            num_format: None,
        })
    }

    /// Set the function: 'sum', 'count', 'average', 'max', 'min', 'product',
    /// 'countNumbers', 'stdDev', 'stdDevP', 'var' or 'varP'
    #[napi]
    pub fn set_function(&mut self, func: String) -> Result<&Self> {
        self.function = PivotTableFunction::from_name(&func).ok_or_else(|| {
            invalid_arg(format!(
                "Invalid pivot table function: {func}. Use 'sum', 'count', 'average', 'max', 'min', 'product', 'countNumbers', 'stdDev', 'stdDevP', 'var' or 'varP'"
            ))
        })?;
        Ok(self)
    }

    /// Set the name to show instead of one like "Sum of Volume"
    #[napi]
    pub fn set_custom_name(&mut self, name: String) -> Result<&Self> {
        // [MS-OI29500] 2.1.752
        const MAX_LEN: usize = 32767;
        let len = name.encode_utf16().count();
        if !(1..=MAX_LEN).contains(&len) {
            return Err(invalid_arg(format!(
                "The custom name of a pivot table value field needs 1 to {MAX_LEN} characters, got {len}"
            )));
        }
        self.custom_name = Some(name);
        Ok(self)
    }

    /// Set the number format of the values
    #[napi]
    pub fn set_num_format(&mut self, num_format: String) -> Result<&Self> {
        if num_format.is_empty() {
            return Err(invalid_arg(
                "The number format of a pivot table value field must not be empty",
            ));
        }
        self.num_format = Some(num_format);
        Ok(self)
    }
}

impl RuscPivotTableValueField {
    /// The name that Excel gives the field unless another field has it.
    fn default_name(&self) -> String {
        let function = match self.function {
            PivotTableFunction::Sum => "Sum",
            PivotTableFunction::Count | PivotTableFunction::CountNumbers => "Count",
            PivotTableFunction::Average => "Average",
            PivotTableFunction::Max => "Max",
            PivotTableFunction::Min => "Min",
            PivotTableFunction::Product => "Product",
            PivotTableFunction::StdDev => "StdDev",
            PivotTableFunction::StdDevP => "StdDevp",
            PivotTableFunction::Var => "Var",
            PivotTableFunction::VarP => "Varp",
        };
        format!("{function} of {}", self.field)
    }

    /// The `rust_xlsxwriter` value field with the name to show. It checks on
    /// saving that no header has the same name, but only for a custom name, so
    /// the default one is set as well.
    fn to_value_field(&self, name: &str) -> PivotTableValueField {
        let value_field = PivotTableValueField::new(&self.field)
            .set_function(self.function.clone())
            .set_custom_name(name);
        match &self.num_format {
            Some(num_format) => value_field.set_num_format(num_format),
            None => value_field,
        }
    }
}

/// A pivot table: its source, fields and look.
#[napi]
pub struct RuscPivotTable {
    source: Option<SheetRange>,
    field_names: Vec<String>,
    row_fields: Vec<String>,
    column_fields: Vec<String>,
    filter_fields: Vec<String>,
    /// The value fields with the names to show.
    value_fields: Vec<(String, RuscPivotTableValueField)>,
    layout: PivotTableLayout,
    style: PivotTableStyle,
    has_row_grand_totals: bool,
    has_column_grand_totals: bool,
}

impl Default for RuscPivotTable {
    fn default() -> Self {
        Self::new()
    }
}

#[napi]
impl RuscPivotTable {
    /// Create a pivot table, which needs a data source
    #[napi(constructor)]
    pub fn new() -> Self {
        RuscPivotTable {
            source: None,
            field_names: vec![],
            row_fields: vec![],
            column_fields: vec![],
            filter_fields: vec![],
            value_fields: vec![],
            layout: PivotTableLayout::Compact,
            style: PivotTableStyle::Light16,
            has_row_grand_totals: true,
            has_column_grand_totals: true,
        }
    }

    /// Set the source to a range such as `Sheet1!A1:D9`, whose first row has the
    /// field names
    #[napi]
    pub fn set_data_source(&mut self, range: String) -> Result<&Self> {
        let source = SheetRange::parse(&range).map_err(|reason| {
            invalid_arg(format!(
                "Invalid pivot table data source: {range}. {reason}"
            ))
        })?;
        self.replace_source(source)
    }

    /// Set the source to a range of the worksheet `sheet_name`, whose first row
    /// has the field names
    #[napi]
    pub fn set_data_source_range(
        &mut self,
        sheet_name: String,
        first_row: f64,
        first_col: f64,
        last_row: f64,
        last_col: f64,
    ) -> Result<&Self> {
        check_sheet_name(sheet_name.clone())?;
        let (first_row, first_col, last_row, last_col) =
            range(first_row, first_col, last_row, last_col)?;
        self.replace_source(SheetRange {
            sheet_name,
            first: (first_row, first_col),
            last: (last_row, last_col),
        })
    }

    /// Set the names in the header row of the source, which must be given if the
    /// source worksheet is in constant or low memory mode
    #[napi]
    pub fn set_field_names(&mut self, field_names: Vec<String>) -> Result<&Self> {
        if field_names.is_empty() {
            return Err(invalid_arg("The field names of a pivot table are missing"));
        }
        let mut seen = HashSet::new();
        for name in &field_names {
            check_field_name(name)?;
            if !seen.insert(name.to_lowercase()) {
                return Err(invalid_arg(format!(
                    "The pivot table field name '{name}' is used more than once"
                )));
            }
        }
        self.field_names = field_names;
        Ok(self)
    }

    /// Show the values of a field as row labels
    #[napi]
    pub fn add_row_field(&mut self, name: String) -> Result<&Self> {
        self.check_unused_field(&name)?;
        self.row_fields.push(name);
        Ok(self)
    }

    /// Show the values of a field as column labels
    #[napi]
    pub fn add_column_field(&mut self, name: String) -> Result<&Self> {
        self.check_unused_field(&name)?;
        self.column_fields.push(name);
        Ok(self)
    }

    /// Add a filter for a field above the pivot table
    #[napi]
    pub fn add_filter_field(&mut self, name: String) -> Result<&Self> {
        self.check_unused_field(&name)?;
        self.filter_fields.push(name);
        Ok(self)
    }

    /// Summarize the values of a field. The pivot table keeps a copy.
    #[napi]
    pub fn add_value_field(&mut self, value_field: &RuscPivotTableValueField) -> Result<&Self> {
        let has_name = |name: &str| {
            self.value_fields
                .iter()
                .any(|(other, _)| is_same_name(other, name))
        };
        let name = match &value_field.custom_name {
            Some(name) if has_name(name) => {
                return Err(invalid_arg(format!(
                    "The pivot table already has a value field with the name '{name}'"
                )));
            }
            Some(name) => name.clone(),
            // Excel numbers equal names: "Sum of Volume", "Sum of Volume2".
            None => {
                let name = value_field.default_name();
                let mut unique_name = name.clone();
                let mut number = 2;
                while has_name(&unique_name) {
                    unique_name = format!("{name}{number}");
                    number += 1;
                }
                unique_name
            }
        };
        self.value_fields.push((name, value_field.clone()));
        Ok(self)
    }

    /// Set the layout: 'compact', 'outline' or 'tabular'
    #[napi]
    pub fn set_layout(&mut self, layout: String) -> Result<&Self> {
        self.layout = PivotTableLayout::from_name(&layout).ok_or_else(|| {
            invalid_arg(format!(
                "Invalid pivot table layout: {layout}. Use 'compact', 'outline' or 'tabular'"
            ))
        })?;
        Ok(self)
    }

    /// Set the style: 'none', or 'light', 'medium' or 'dark' with a number from
    /// 1 to 28
    #[napi]
    pub fn set_style(&mut self, style: String) -> Result<&Self> {
        self.style = PivotTableStyle::from_name(&style).ok_or_else(|| {
            invalid_arg(format!(
                "Invalid pivot table style: {style}. Use 'none', 'light1' to 'light28', 'medium1' to 'medium28' or 'dark1' to 'dark28'"
            ))
        })?;
        Ok(self)
    }

    /// Show the grand totals of the rows, in the last column, or not
    #[napi]
    pub fn set_row_grand_totals(&mut self, enable: bool) -> &Self {
        self.has_row_grand_totals = enable;
        self
    }

    /// Show the grand totals of the columns, in the last row, or not
    #[napi]
    pub fn set_column_grand_totals(&mut self, enable: bool) -> &Self {
        self.has_column_grand_totals = enable;
        self
    }
}

impl RuscPivotTable {
    fn replace_source(&mut self, source: SheetRange) -> Result<&Self> {
        if source.first.0 == source.last.0 {
            return Err(invalid_arg(format!(
                "The pivot table data source {} needs a header row and at least one row of data",
                source.to_reference()
            )));
        }
        self.source = Some(source);
        Ok(self)
    }

    /// Checks the name of a field for the rows, columns or filters. Excel takes
    /// a field only once in all of them.
    fn check_unused_field(&self, name: &str) -> Result<()> {
        if self.label_fields().any(|other| other == name) {
            return Err(invalid_arg(format!(
                "The field '{name}' is already a row, column or filter field of the pivot table"
            )));
        }
        check_field_name(name)
    }

    fn label_fields(&self) -> impl Iterator<Item = &String> {
        self.row_fields
            .iter()
            .chain(&self.column_fields)
            .chain(&self.filter_fields)
    }

    /// The `rust_xlsxwriter` pivot table and its source, if the settings go
    /// together.
    pub(crate) fn checked(&self) -> Result<(PivotTable, &SheetRange)> {
        let source = self.source.as_ref().ok_or_else(|| {
            invalid_arg("A pivot table needs a data source: call setDataSource()")
        })?;
        if self.has_field_names() {
            self.check_field_names(source)?;
        }

        let mut pivot_table = PivotTable::new()
            .set_data_source((
                source.sheet_name.as_str(),
                source.first.0,
                source.first.1,
                source.last.0,
                source.last.1,
            ))
            .set_field_names(&self.field_names)
            .set_layout(self.layout.clone())
            .set_style(self.style.clone())
            .set_row_grand_totals(self.has_row_grand_totals)
            .set_column_grand_totals(self.has_column_grand_totals);
        for name in &self.row_fields {
            pivot_table = pivot_table.add_row_field(name);
        }
        for name in &self.column_fields {
            pivot_table = pivot_table.add_column_field(name);
        }
        for name in &self.filter_fields {
            pivot_table = pivot_table.add_filter_field(name);
        }
        for (name, value_field) in &self.value_fields {
            pivot_table = pivot_table.add_value_field(&value_field.to_value_field(name));
        }
        Ok((pivot_table, source))
    }

    pub(crate) fn has_field_names(&self) -> bool {
        !self.field_names.is_empty()
    }

    /// Checks the fields against the names from `set_field_names()`.
    fn check_field_names(&self, source: &SheetRange) -> Result<()> {
        let columns = usize::from(source.last.1 - source.first.1) + 1;
        if self.field_names.len() != columns {
            return Err(invalid_arg(format!(
                "The pivot table has {} field names, but its data source {} has {columns} columns",
                self.field_names.len(),
                source.to_reference()
            )));
        }
        let value_fields = self.value_fields.iter().map(|(_, field)| &field.field);
        for name in self.label_fields().chain(value_fields) {
            if !self.field_names.contains(name) {
                return Err(invalid_arg(format!(
                    "The pivot table field '{name}' is not one of its field names"
                )));
            }
        }
        for (name, _) in &self.value_fields {
            if self
                .field_names
                .iter()
                .any(|other| is_same_name(other, name))
            {
                return Err(invalid_arg(format!(
                    "The value field name '{name}' is also a field name of the pivot table: set another one with setCustomName()"
                )));
            }
        }
        Ok(())
    }

    /// The first row of the body, which is below the filters and an empty row, if
    /// the pivot table is at `row`.
    pub(crate) fn body_row(&self, row: u32) -> u32 {
        match self.filter_fields.len() as u32 {
            0 => row,
            filters => row + filters + 1,
        }
    }

    /// Checks that the worksheet has room for the cells that the pivot table has
    /// with any data, if it is at `row` and `col`.
    pub(crate) fn check_position(&self, row: u32, col: u16) -> Result<()> {
        let has_body = !(self.row_fields.is_empty()
            && self.column_fields.is_empty()
            && self.value_fields.is_empty());
        let rows = self.body_row(0) + if has_body { 2 } else { 1 };

        let label_columns = match self.layout {
            PivotTableLayout::Compact => self.row_fields.len().min(1),
            PivotTableLayout::Outline | PivotTableLayout::Tabular => self.row_fields.len(),
        };
        // A filter has a label and a value.
        let filter_columns = if self.filter_fields.is_empty() { 1 } else { 2 };
        let columns = filter_columns.max(label_columns + self.value_fields.len());

        if row + rows > MAX_ROWS || usize::from(col) + columns > usize::from(MAX_COLS) {
            return Err(invalid_arg(format!(
                "The pivot table needs at least {rows} rows and {columns} columns, which the worksheet doesn't have from {} on",
                rust_xlsxwriter::utility::row_col_to_cell(row, col)
            )));
        }
        Ok(())
    }
}
