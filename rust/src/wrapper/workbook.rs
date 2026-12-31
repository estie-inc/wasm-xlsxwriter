use std::sync::Arc;

use rust_xlsxwriter as xlsx;
use wasm_bindgen::prelude::*;

use super::{integer, WasmResult};
use crate::generated::{Workbook, Worksheet};

impl Workbook {
    pub(super) fn worksheet_at(&self, index: usize) -> Worksheet {
        Worksheet {
            workbook: Arc::clone(&self.inner),
            index,
        }
    }
}

#[wasm_bindgen]
impl Workbook {
    /// Add a new worksheet to the workbook.
    ///
    /// The worksheet is named `Sheet1`, `Sheet2`, etc. in the order it was
    /// added, unless a name is set with {@link Worksheet#setName}. Every
    /// {@link Worksheet} object refers to the same sheet inside the workbook,
    /// so several of them can be used at the same time.
    #[wasm_bindgen(js_name = "addWorksheet")]
    pub fn add_worksheet(&self) -> WasmResult<Worksheet> {
        let mut workbook = self.lock()?;
        workbook.add_worksheet();
        Ok(self.worksheet_at(workbook.worksheets().len() - 1))
    }

    /// Add a new chartsheet to the workbook.
    ///
    /// A chartsheet is a worksheet that only contains a chart, added with
    /// {@link Worksheet#insertChart}.
    #[wasm_bindgen(js_name = "addChartsheet")]
    pub fn add_chartsheet(&self) -> WasmResult<Worksheet> {
        let mut workbook = self.lock()?;
        workbook.add_chartsheet();
        Ok(self.worksheet_at(workbook.worksheets().len() - 1))
    }

    /// Get all worksheets, including chartsheets, in the order they were added.
    ///
    /// Changes to a worksheet are applied to the workbook, but changes to the
    /// array itself are not.
    pub fn worksheets(&self) -> WasmResult<Vec<Worksheet>> {
        let count = self.lock()?.worksheets().len();
        Ok((0..count).map(|index| self.worksheet_at(index)).collect())
    }

    /// Get a worksheet by its index in the order the worksheets were added.
    #[wasm_bindgen(js_name = "worksheetFromIndex")]
    pub fn worksheet_from_index(
        &self,
        #[wasm_bindgen(unchecked_param_type = "Integer")] index: f64,
    ) -> WasmResult<Worksheet> {
        let index = integer(index)?;
        self.lock()?.worksheet_from_index(index)?;
        Ok(self.worksheet_at(index))
    }

    /// Get a worksheet by its name.
    #[wasm_bindgen(js_name = "worksheetFromName")]
    pub fn worksheet_from_name(&self, name: &str) -> WasmResult<Worksheet> {
        let index = self
            .lock()?
            .worksheets()
            .iter()
            .position(|worksheet| worksheet.name() == name)
            .ok_or_else(|| xlsx::XlsxError::UnknownWorksheetNameOrIndex(name.to_string()))?;
        Ok(self.worksheet_at(index))
    }

    /// Save the workbook as an xlsx file and return its bytes.
    #[wasm_bindgen(js_name = "saveToBufferSync")]
    pub fn save_to_buffer_sync(&self) -> WasmResult<Vec<u8>> {
        Ok(self.lock()?.save_to_buffer()?)
    }
}
