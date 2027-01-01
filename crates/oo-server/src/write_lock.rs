//! Serialize each snapshot from the authorization check through publication of
//! its database pointer. Policy, cross-workbook and structural changes require
//! exclusive access to the whole store, even across local server processes.
use crate::{error::AppError, store::StoreError};
use std::collections::HashMap;
use std::fs::{File, TryLockError};
use std::path::{Path, PathBuf};
use std::sync::{Arc, Weak};
use std::time::Duration;
use tokio::sync::{Mutex, OwnedMutexGuard, RwLock, RwLockReadGuard, RwLockWriteGuard};

pub(crate) const FILE_NAME: &str = ".oo-write.lock";
const LOCK_TIMEOUT: Duration = Duration::from_secs(10);
const DIRECTORY_LOCKS: bool = cfg!(any(target_os = "linux", target_os = "macos"));

pub struct WriteLock {
    local: RwLock<()>,
    queues: std::sync::Mutex<HashMap<String, Weak<Mutex<()>>>>,
    path: Option<PathBuf>,
}

impl Default for WriteLock {
    fn default() -> Self {
        Self {
            // Bound the number of simultaneously decoded and staged snapshots.
            local: RwLock::with_max_readers((), 4),
            queues: Default::default(),
            path: None,
        }
    }
}

#[must_use]
pub struct WriteGuard<'a> {
    _file: Option<File>,
    _local: RwLockWriteGuard<'a, ()>,
}

// A workbook permit cannot substitute for WriteGuard in cross-file checks.
// Close both independent handles before admitting the next local waiter.
#[must_use]
pub(crate) struct WorkbookGuard<'a> {
    _directory: File,
    _global: File,
    _local: RwLockReadGuard<'a, ()>,
    _queue: OwnedMutexGuard<()>,
}

impl WriteLock {
    pub fn for_directory(dir: &Path) -> std::io::Result<Self> {
        let path = dir.join(FILE_NAME);
        match File::create_new(&path) {
            Ok(_) => {}
            Err(e) if e.kind() == std::io::ErrorKind::AlreadyExists => {
                let meta = path.symlink_metadata()?;
                if !meta.is_file() || meta.len() != 0 {
                    return Err(std::io::Error::other("Office 写锁文件无效"));
                }
            }
            Err(e) => return Err(e),
        }
        Ok(Self {
            path: Some(path),
            ..Self::default()
        })
    }

    pub async fn lock(&self) -> Result<WriteGuard<'_>, AppError> {
        let local = self.local.write().await;
        let file = match &self.path {
            None => None,
            Some(path) => Some(
                tokio::time::timeout(LOCK_TIMEOUT, global_lock(path, false))
                    .await
                    .map_err(|_| AppError::WriterBusy)??,
            ),
        };
        Ok(WriteGuard {
            _file: file,
            _local: local,
        })
    }

    // Same-book waiters queue before taking shared access so a pending
    // revocation can run ahead of a backlog of cell edits.
    pub(crate) async fn workbook(&self, id: &str) -> Result<Option<WorkbookGuard<'_>>, AppError> {
        let Some(path) = &self.path else {
            return Ok(None);
        };
        if !DIRECTORY_LOCKS || id.len() != 36 || uuid::Uuid::parse_str(id).is_err() {
            return Ok(None);
        }
        let queue = {
            let mut queues = self.queues.lock().unwrap_or_else(|e| e.into_inner());
            if let Some(queue) = queues.get(id).and_then(Weak::upgrade) {
                queue
            } else {
                queues.retain(|_, q| q.strong_count() != 0);
                let queue = Arc::new(Mutex::new(()));
                queues.insert(id.to_owned(), Arc::downgrade(&queue));
                queue
            }
        }
        .lock_owned()
        .await;
        // Use a single deadline across all OS locks. A peer waiting for the
        // same workbook must not then wait another full timeout for the store.
        tokio::time::timeout(LOCK_TIMEOUT, self.admit_workbook(path, id, queue))
            .await
            .map_err(|_| AppError::WriterBusy)?
    }

    async fn admit_workbook(
        &self,
        path: &Path,
        id: &str,
        queue: OwnedMutexGuard<()>,
    ) -> Result<Option<WorkbookGuard<'_>>, AppError> {
        // The canonical snapshots are renamed inside this stable directory.
        // Do not lock a specific revision, which changes after every commit.
        let dir = path.with_file_name("blobs").join(id).join("artifacts");
        let directory = match tokio::fs::File::open(dir).await {
            Ok(file) => file,
            // Deleted between routing and admission, or legacy storage layout.
            // The exclusive path rechecks the head and authorizes again.
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => return Ok(None),
            Err(e) => return Err(StoreError::Io(e).into()),
        };
        if !directory.metadata().await.map_err(StoreError::Io)?.is_dir() {
            return Err(StoreError::Io(std::io::Error::other("工作簿快照目录无效")).into());
        }
        let directory = directory.into_std().await;
        wait_for_lock(&directory, false).await?;
        let local = self.local.read().await;
        let global = global_lock(path, true).await?;
        Ok(Some(WorkbookGuard {
            _directory: directory,
            _global: global,
            _local: local,
            _queue: queue,
        }))
    }
}

// A writer waiting for exclusive ownership closes admission to new shared
// holders in other processes. The root directory is locked only during
// admission. The original .oo-write.lock stays held through the full commit.
async fn global_lock(path: &Path, shared: bool) -> Result<File, AppError> {
    let file = tokio::fs::OpenOptions::new()
        .read(true)
        .write(true)
        .open(path)
        .await
        .map_err(StoreError::Io)?
        .into_std()
        .await;
    let _admission = if DIRECTORY_LOCKS {
        let root = path
            .parent()
            .filter(|p| !p.as_os_str().is_empty())
            .unwrap_or(Path::new("."));
        let gate = tokio::fs::File::open(root)
            .await
            .map_err(StoreError::Io)?
            .into_std()
            .await;
        wait_for_lock(&gate, shared).await?;
        Some(gate)
    } else {
        None
    };
    wait_for_lock(&file, shared).await?;
    Ok(file)
}

// Polling keeps cancellation prompt and leaves no blocking lock task behind.
async fn wait_for_lock(file: &File, shared: bool) -> Result<(), AppError> {
    loop {
        let result = if shared {
            file.try_lock_shared()
        } else {
            file.try_lock()
        };
        match result {
            Ok(()) => return Ok(()),
            Err(TryLockError::WouldBlock) => tokio::time::sleep(Duration::from_millis(2)).await,
            Err(TryLockError::Error(e)) => return Err(StoreError::Io(e).into()),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use tokio::time::timeout;

    #[tokio::test]
    async fn independent_instances_exclude_writers_and_cancel_cleanly() {
        let dir = std::env::temp_dir().join(uuid::Uuid::new_v4().to_string());
        std::fs::create_dir(&dir).unwrap();
        let a = WriteLock::for_directory(&dir).unwrap();
        let b = WriteLock::for_directory(&dir).unwrap();
        let first = a.lock().await.unwrap();
        // Open an independent handle and prove contention before cancelling.
        let probe = File::options()
            .read(true)
            .write(true)
            .open(dir.join(FILE_NAME))
            .unwrap();
        assert!(matches!(probe.try_lock(), Err(TryLockError::WouldBlock)));
        assert!(timeout(Duration::from_millis(25), b.lock()).await.is_err());
        drop(first);
        let next = timeout(Duration::from_secs(2), b.lock())
            .await
            .unwrap()
            .unwrap();
        assert!(matches!(probe.try_lock(), Err(TryLockError::WouldBlock)));
        drop(next);
        probe.try_lock().unwrap();
        drop(probe);
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[tokio::test]
    async fn missing_or_invalid_lock_never_falls_back_to_local_access() {
        let dir = std::env::temp_dir().join(uuid::Uuid::new_v4().to_string());
        std::fs::create_dir(&dir).unwrap();
        let lock = WriteLock::for_directory(&dir).unwrap();
        let path = dir.join(FILE_NAME);
        std::fs::remove_file(&path).unwrap();
        assert!(matches!(lock.lock().await, Err(AppError::Store(_))));
        assert!(!path.exists());
        std::fs::write(&path, b"unexpected").unwrap();
        assert!(WriteLock::for_directory(&dir).is_err());
        assert_eq!(std::fs::read(&path).unwrap(), b"unexpected");
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[cfg(any(target_os = "macos", target_os = "linux"))]
    fn fixture() -> (PathBuf, Vec<String>) {
        let root = std::env::temp_dir().join(uuid::Uuid::new_v4().to_string());
        let ids = (0..5)
            .map(|_| {
                let id = uuid::Uuid::new_v4().to_string();
                std::fs::create_dir_all(root.join("blobs").join(&id).join("artifacts")).unwrap();
                id
            })
            .collect();
        (root, ids)
    }

    #[cfg(any(target_os = "macos", target_os = "linux"))]
    #[tokio::test]
    async fn workbook_exclusion_applies_across_instances_and_releases_on_cancel() {
        let (dir, ids) = fixture();
        let a = WriteLock::for_directory(&dir).unwrap();
        let b = WriteLock::for_directory(&dir).unwrap();
        let brief = Duration::from_millis(40);
        let first = a.workbook(&ids[0]).await.unwrap().unwrap();
        let other = b.workbook(&ids[1]).await.unwrap().unwrap();
        assert!(timeout(brief, b.workbook(&ids[0])).await.is_err());
        assert!(timeout(brief, a.workbook(&ids[0])).await.is_err());
        drop(other);
        assert!(timeout(brief, b.lock()).await.is_err());
        // Cancelling the exclusive waiter frees the admission gate.
        drop(b.workbook(&ids[2]).await.unwrap().unwrap());
        drop(first);
        let exclusive = a.lock().await.unwrap();
        assert!(timeout(brief, b.workbook(&ids[0])).await.is_err());
        drop(exclusive);
        drop(a.workbook(&ids[0]).await.unwrap().unwrap());
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[cfg(any(target_os = "macos", target_os = "linux"))]
    #[tokio::test]
    async fn pending_exclusive_writer_prevents_another_process_from_extending_the_burst() {
        let (dir, ids) = fixture();
        let a = WriteLock::for_directory(&dir).unwrap();
        let b = WriteLock::for_directory(&dir).unwrap();
        let first = a.workbook(&ids[0]).await.unwrap().unwrap();
        let writer = b.lock();
        tokio::pin!(writer);
        // Poll until the exclusive waiter has closed the admission gate.
        let probe = File::open(&dir).unwrap();
        let wait = async {
            loop {
                match probe.try_lock_shared() {
                    Err(TryLockError::WouldBlock) => break,
                    Ok(()) => probe.unlock().unwrap(),
                    Err(e) => panic!("{e}"),
                }
                tokio::time::sleep(Duration::from_millis(2)).await;
            }
        };
        tokio::select! {
            _ = &mut writer => panic!("writer admitted during active workbook edit"),
            r = timeout(Duration::from_secs(2),wait) => r.unwrap(),
        }
        let next = a.workbook(&ids[1]);
        tokio::pin!(next);
        assert!(timeout(Duration::from_millis(40), &mut next).await.is_err());
        drop(first);
        let exclusive = writer.await.unwrap();
        assert!(timeout(Duration::from_millis(40), &mut next).await.is_err());
        drop(exclusive);
        drop(next.await.unwrap().unwrap());
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[cfg(any(target_os = "macos", target_os = "linux"))]
    #[tokio::test]
    async fn bound_parallel_workbooks_and_require_the_shared_lock_file() {
        let (dir, ids) = fixture();
        let a = WriteLock::for_directory(&dir).unwrap();
        let mut writers = Vec::new();
        for id in &ids[..4] {
            writers.push(a.workbook(id).await.unwrap().unwrap());
        }
        assert!(timeout(Duration::from_millis(40), a.workbook(&ids[4]))
            .await
            .is_err());
        drop(writers);
        drop(a.workbook(&ids[4]).await.unwrap().unwrap());
        assert!(a.workbook("../legacy").await.unwrap().is_none());
        assert!(a
            .workbook(&uuid::Uuid::new_v4().to_string())
            .await
            .unwrap()
            .is_none());
        std::fs::remove_file(dir.join(FILE_NAME)).unwrap();
        assert!(matches!(a.workbook(&ids[0]).await, Err(AppError::Store(_))));
        std::fs::remove_dir_all(dir).unwrap();
    }
}
