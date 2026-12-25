//! The `rust_xlsxwriter` workbook that a `RuscWorkbook`, its worksheets and
//! its background saves share.

use std::sync::Arc;
use std::sync::atomic::{AtomicBool, Ordering};

use napi::bindgen_prelude::*;
use parking_lot::{Mutex, MutexGuard};
use rust_xlsxwriter::Workbook;

pub(crate) struct SharedWorkbook {
    workbook: Mutex<Workbook>,
    /// Whether a `PendingSave` exists.
    saving: AtomicBool,
}

impl SharedWorkbook {
    pub(crate) fn new() -> Self {
        Self {
            workbook: Mutex::new(Workbook::new()),
            saving: AtomicBool::new(false),
        }
    }

    /// Locks the workbook for a call from JavaScript. Fails during a background
    /// save: waiting for the lock would block the event loop until it is done.
    pub(crate) fn lock(&self) -> Result<MutexGuard<'_, Workbook>> {
        if self.saving.load(Ordering::Acquire) {
            return Err(saving_error());
        }
        Ok(self.workbook.lock())
    }

    /// Reserves the workbook for a background save, until the returned value is
    /// dropped. Called when the save is requested rather than when its thread
    /// starts, so that whether a later call fails doesn't depend on timing.
    pub(crate) fn begin_save(self: &Arc<Self>) -> Result<PendingSave> {
        if self.saving.swap(true, Ordering::AcqRel) {
            return Err(saving_error());
        }
        Ok(PendingSave(Arc::clone(self)))
    }
}

fn saving_error() -> Error {
    Error::new(
        Status::GenericFailure,
        "The workbook is being saved: await the pending save before using the workbook",
    )
}

/// The exclusive use of a workbook by a background save.
pub(crate) struct PendingSave(Arc<SharedWorkbook>);

impl PendingSave {
    pub(crate) fn workbook(&self) -> MutexGuard<'_, Workbook> {
        self.0.workbook.lock()
    }
}

impl Drop for PendingSave {
    fn drop(&mut self) {
        self.0.saving.store(false, Ordering::Release);
    }
}
