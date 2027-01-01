//! The `rust_xlsxwriter` workbook that a `RuscWorkbook`, its worksheets and
//! its background saves share.

use std::any::Any;
use std::collections::{HashMap, HashSet};
use std::panic::{AssertUnwindSafe, catch_unwind};
use std::sync::Arc;
use std::sync::atomic::{AtomicBool, AtomicU32, Ordering};

use napi::bindgen_prelude::*;
use parking_lot::{Mutex, MutexGuard};
use rust_xlsxwriter::Workbook;

use crate::image::{ImageDescription, RuscImage};

pub(crate) struct SharedWorkbook {
    workbook: Mutex<Workbook>,
    /// Whether a `PendingSave` exists.
    saving: AtomicBool,
    /// Set while `rust_xlsxwriter` saves the workbook, and left set if it
    /// panics; see `run_save`.
    incomplete: AtomicBool,
    /// How many saves were started.
    save_count: AtomicU32,
    /// The descriptions of the image files embedded in cells, by the hash of
    /// the file.
    embedded_images: Mutex<HashMap<u64, ImageDescription>>,
    /// The indices of the worksheets in constant and low memory mode.
    disk_worksheets: Mutex<HashSet<usize>>,
    /// The largest column width in pixels, which depends on the default format.
    max_column_width: AtomicU32,
}

impl SharedWorkbook {
    pub(crate) fn new() -> Self {
        Self {
            workbook: Mutex::new(Workbook::new()),
            saving: AtomicBool::new(false),
            incomplete: AtomicBool::new(false),
            save_count: AtomicU32::new(0),
            embedded_images: Mutex::new(HashMap::new()),
            disk_worksheets: Mutex::new(HashSet::new()),
            max_column_width: AtomicU32::new(1790),
        }
    }

    /// Locks the workbook for a call from JavaScript. Fails during a background
    /// save: waiting for the lock would block the event loop until it is done.
    pub(crate) fn lock(&self) -> Result<MutexGuard<'_, Workbook>> {
        if self.saving.load(Ordering::Acquire) {
            return Err(saving_error());
        }
        self.check_complete()?;
        Ok(self.workbook.lock())
    }

    /// Fails after a save that panicked.
    fn check_complete(&self) -> Result<()> {
        if self.incomplete.load(Ordering::Acquire) {
            return Err(Error::new(
                Status::GenericFailure,
                "The workbook can't be used any more: rust_xlsxwriter failed unexpectedly while saving it and may have lost some of its content. Create the workbook again",
            ));
        }
        Ok(())
    }

    /// Saves the workbook on the calling thread.
    pub(crate) fn save<T>(&self, save: impl FnOnce(&mut Workbook) -> Result<T>) -> Result<T> {
        let mut workbook = self.lock()?;
        self.save_count.fetch_add(1, Ordering::Relaxed);
        self.run_save(&mut workbook, save)
    }

    /// Runs the saving code of `rust_xlsxwriter` and turns a panic in it into an
    /// error: a panic that reaches Node.js ends the process.
    ///
    /// The workbook can't be used after a panic. `rust_xlsxwriter` takes the
    /// cells out of a worksheet while it writes them, so a later save could
    /// silently write a file without them, and its own locks may be poisoned,
    /// so that other calls would panic too.
    ///
    /// WebAssembly can't catch panics: there a panic traps and leaves the
    /// workbook locked. `incomplete` is therefore set before the save, so that
    /// later calls fail instead of waiting for the lock.
    fn run_save<T>(
        &self,
        workbook: &mut Workbook,
        save: impl FnOnce(&mut Workbook) -> Result<T>,
    ) -> Result<T> {
        self.incomplete.store(true, Ordering::Release);
        let result = catch_unwind(AssertUnwindSafe(|| save(workbook)))
            .map_err(|panic| panic_error(&*panic))?;
        self.incomplete.store(false, Ordering::Release);
        result
    }

    /// How many saves of the workbook were started, whether or not they succeeded.
    pub(crate) fn save_count(&self) -> u32 {
        self.save_count.load(Ordering::Relaxed)
    }

    /// Reserves the workbook for a background save, until the returned value is
    /// dropped. Called when the save is requested rather than when its thread
    /// starts, so that whether a later call fails doesn't depend on timing.
    pub(crate) fn begin_save(self: &Arc<Self>) -> Result<PendingSave> {
        if self.saving.swap(true, Ordering::AcqRel) {
            return Err(saving_error());
        }
        let pending = PendingSave(Arc::clone(self));
        self.check_complete()?;
        self.save_count.fetch_add(1, Ordering::Relaxed);
        Ok(pending)
    }

    /// Takes note of a worksheet that writes its rows to disk as they are
    /// completed.
    pub(crate) fn note_disk_worksheet(&self, index: usize) {
        self.disk_worksheets.lock().insert(index);
    }

    pub(crate) fn is_disk_worksheet(&self, index: usize) -> bool {
        self.disk_worksheets.lock().contains(&index)
    }

    /// The largest column width in pixels. `rust_xlsxwriter` reduces a larger one.
    pub(crate) fn max_column_width(&self) -> u32 {
        self.max_column_width.load(Ordering::Relaxed)
    }

    pub(crate) fn set_max_column_width(&self, width: u32) {
        self.max_column_width.store(width, Ordering::Relaxed);
    }

    /// Embeds an image in a cell with `embed`. Fails if the workbook has the
    /// same image file with another description: `rust_xlsxwriter` stores an
    /// embedded file once and would silently use the first description.
    pub(crate) fn embed_image(
        &self,
        image: &RuscImage,
        embed: impl FnOnce() -> Result<()>,
    ) -> Result<()> {
        let mut embedded = self.embedded_images.lock();
        let description = image.description();
        if embedded
            .get(&image.data_hash())
            .is_some_and(|first| first != description)
        {
            return Err(Error::new(
                Status::InvalidArg,
                "The same image file is already embedded with another alt text or decorative setting: a workbook stores them once per embedded file",
            ));
        }
        embed()?;
        embedded.insert(image.data_hash(), description.clone());
        Ok(())
    }
}

fn saving_error() -> Error {
    Error::new(
        Status::GenericFailure,
        "The workbook is being saved: await the pending save before using the workbook",
    )
}

/// The error for a panic in `rust_xlsxwriter`. Rust has already printed the
/// message and the place of the panic to stderr. For a panic on one of the
/// threads that write the worksheets, that is the only place with its message.
fn panic_error(panic: &(dyn Any + Send)) -> Error {
    let message = panic
        .downcast_ref::<&str>()
        .copied()
        .or_else(|| panic.downcast_ref::<String>().map(String::as_str))
        .unwrap_or("unknown error");
    Error::new(
        Status::GenericFailure,
        format!("rust_xlsxwriter failed unexpectedly while saving the workbook: {message}"),
    )
}

/// The exclusive use of a workbook by a background save.
pub(crate) struct PendingSave(Arc<SharedWorkbook>);

impl PendingSave {
    /// Saves the workbook on the thread of the background save.
    pub(crate) fn save<T>(&self, save: impl FnOnce(&mut Workbook) -> Result<T>) -> Result<T> {
        self.0.run_save(&mut self.0.workbook.lock(), save)
    }
}

impl Drop for PendingSave {
    fn drop(&mut self) {
        self.0.saving.store(false, Ordering::Release);
    }
}
