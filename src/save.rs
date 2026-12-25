//! Saving a workbook, on the calling thread or in the background.

use napi::bindgen_prelude::*;
use rust_xlsxwriter::Workbook;

use crate::shared::PendingSave;

pub(crate) fn save_to_file(workbook: &mut Workbook, filename: &str) -> Result<()> {
    workbook.save(filename).map_err(|e| {
        Error::new(
            Status::GenericFailure,
            format!("Failed to save workbook: {}", e),
        )
    })
}

pub(crate) fn save_to_vec(workbook: &mut Workbook) -> Result<Vec<u8>> {
    workbook.save_to_buffer().map_err(|e| {
        Error::new(
            Status::GenericFailure,
            format!("Failed to save to buffer: {}", e),
        )
    })
}

/// Writes a workbook somewhere and returns what the promise resolves with.
type Save<T> = Box<dyn Fn(&mut Workbook) -> Result<T> + Send>;

/// A save that runs on a libuv worker thread and settles a promise.
///
/// `resolve` and `reject` run on the JavaScript thread before the promise
/// settles. They end the `PendingSave`, so the workbook is usable again exactly
/// when the caller sees the result. A cancelled task ends it when dropped.
pub struct SaveTask<T> {
    pending: Option<PendingSave>,
    save: Save<T>,
}

impl<T> SaveTask<T> {
    pub(crate) fn new(
        pending: PendingSave,
        save: impl Fn(&mut Workbook) -> Result<T> + Send + 'static,
    ) -> Self {
        Self {
            pending: Some(pending),
            save: Box::new(save),
        }
    }

    fn run(&self) -> Result<T> {
        let pending = self.pending.as_ref().expect("a task is computed once");
        (self.save)(&mut pending.workbook())
    }
}

impl Task for SaveTask<()> {
    type Output = ();
    type JsValue = ();

    fn compute(&mut self) -> Result<()> {
        self.run()
    }

    fn resolve(&mut self, _env: Env, (): ()) -> Result<()> {
        self.pending = None;
        Ok(())
    }

    fn reject(&mut self, _env: Env, error: Error) -> Result<()> {
        self.pending = None;
        Err(error)
    }
}

impl Task for SaveTask<Vec<u8>> {
    type Output = Vec<u8>;
    type JsValue = Buffer;

    fn compute(&mut self) -> Result<Vec<u8>> {
        self.run()
    }

    fn resolve(&mut self, _env: Env, output: Vec<u8>) -> Result<Buffer> {
        self.pending = None;
        Ok(Buffer::from(output))
    }

    fn reject(&mut self, _env: Env, error: Error) -> Result<Buffer> {
        self.pending = None;
        Err(error)
    }
}
