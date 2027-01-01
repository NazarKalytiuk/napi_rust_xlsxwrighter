//! The `rust_xlsxwriter` workbook that a `RuscWorkbook`, its worksheets and
//! its background saves share.

use std::collections::{HashMap, HashSet};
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
        Ok(self.workbook.lock())
    }

    /// Locks the workbook for a save on the calling thread.
    pub(crate) fn lock_to_save(&self) -> Result<MutexGuard<'_, Workbook>> {
        let workbook = self.lock()?;
        self.save_count.fetch_add(1, Ordering::Relaxed);
        Ok(workbook)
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
        self.save_count.fetch_add(1, Ordering::Relaxed);
        Ok(PendingSave(Arc::clone(self)))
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
