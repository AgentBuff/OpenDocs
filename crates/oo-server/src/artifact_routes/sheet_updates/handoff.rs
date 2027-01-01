//! Overlap a waiting writer's JSON decode with the previous writer's durable put.
//! Never authorize from memory. Only the *decoded representation* is reusable,
//! after reading and authenticating the registered snapshot again under the lock.
use super::Write;
use crate::artifact_routes::{check_head, decode_envelope, decode_head, verified_object};
use crate::db::{ArtifactBlobKeys, ArtifactMeta};
use crate::{error::AppError, AppState};
use oo_schema::ArtifactEnvelope;
use std::sync::Arc;
use tokio::sync::{Semaphore, SemaphorePermit};
use tokio::task::JoinHandle;

// Keep speculative work bounded even if many files have simultaneous writers.
// The permit follows the decoded value until consumed or dropped. Never wait for it.
static SLOTS: Semaphore = Semaphore::const_new(2);
const MIN_BYTES: usize = 128 * 1024;
// The 100k-cell roster has about 8.6 MB of JSON before sheet metadata.
const MAX_BYTES: usize = 12 * 1024 * 1024;

pub(crate) struct Job(JoinHandle<Option<(ArtifactEnvelope, SemaphorePermit<'static>)>>);

impl Drop for Job {
    fn drop(&mut self) {
        // A queued blocking job can be cancelled. A running one retains the
        // permit until it exits even if its originating request disappears.
        self.0.abort();
    }
}

pub(super) struct Ready {
    tenant: String,
    key: String,
    checksum: String,
    job: Job,
}

impl Write {
    pub(crate) fn prepare(&self, bytes: &Arc<Vec<u8>>) -> Option<Job> {
        if !(MIN_BYTES..=MAX_BYTES).contains(&bytes.len()) || self.updates.0.borrow().pending < 2 {
            return None;
        }
        let permit = SLOTS.try_acquire().ok()?;
        let bytes = bytes.clone();
        // Decode the serialized bytes, not a clone of the engine state: this
        // follows the same normalization and validation as a cold reopen.
        Some(Job(tokio::task::spawn_blocking(move || {
            Some((decode_envelope(&bytes).ok()?, permit))
        })))
    }

    // Called only after a successful database commit, still under the write lock.
    pub(crate) fn publish(&self, meta: &ArtifactMeta, key: String, checksum: String, job: Job) {
        let mut candidate = Some(Ready {
            tenant: meta.tenant_id.clone(),
            key,
            checksum,
            job,
        });
        self.updates.0.send_if_modified(|batch| {
            if batch.pending > 1 {
                std::mem::swap(&mut batch.next, &mut candidate);
            }
            false
        });
    }

    pub(crate) async fn read(
        &self,
        state: &AppState,
        meta: &ArtifactMeta,
        blobs: &ArtifactBlobKeys,
    ) -> Result<(ArtifactEnvelope, bool), AppError> {
        let key = &blobs.snapshot_key;
        let (bytes, checksum) = verified_object(state, &meta.id, key, "snapshot").await?;
        self.decode_verified(meta, key, &checksum, &bytes).await
    }

    async fn decode_verified(
        &self,
        meta: &ArtifactMeta,
        key: &str,
        checksum: &str,
        bytes: &[u8],
    ) -> Result<(ArtifactEnvelope, bool), AppError> {
        let mut next = None;
        self.updates.0.send_if_modified(|batch| {
            next = batch.next.take();
            false
        });
        // Don't hold a watch guard across await. A mismatch, cancelled task
        // or unavailable slot is a normal cold read.
        if let Some(mut ready) = next {
            if ready.key == key && ready.tenant == meta.tenant_id && ready.checksum == checksum {
                if let Ok(Some((artifact, _permit))) = (&mut ready.job.0).await {
                    if let Ok(checked) = check_head(meta, artifact) {
                        return Ok((checked, true));
                    }
                }
            }
        }
        Ok((decode_head(meta, bytes)?, false))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::artifact_routes::{artifact_for, empty_payload, sheet_updates::SheetUpdates};
    use crate::db::ArtifactKind;
    use chrono::Utc;

    fn sample() -> (ArtifactMeta, Arc<Vec<u8>>) {
        let meta = ArtifactMeta {
            tenant_id: "t".into(),
            id: "sheet".into(),
            kind: ArtifactKind::Spreadsheet,
            version: 3,
            title: String::new(),
            owner_id: "owner".into(),
            size: 0,
            starred: false,
            created_at: Utc::now(),
            updated_at: Utc::now(),
        };
        let envelope = artifact_for(&meta.id, 3, empty_payload(meta.kind)).unwrap();
        let mut bytes = serde_json::to_vec(&envelope).unwrap();
        bytes.resize(MIN_BYTES, b' ');
        (meta, Arc::new(bytes))
    }

    #[tokio::test]
    async fn only_matching_verified_bytes_are_reused_once_and_cancellation_releases_the_slot() {
        let hub = SheetUpdates::default();
        let stream = hub.channel("t", "sheet");
        let (meta, bytes) = sample();
        let first = stream.clone().begin();
        assert!(first.prepare(&bytes).is_none());
        let second = stream.clone().begin();
        assert!(first.prepare(&Arc::new(vec![0; MIN_BYTES - 1])).is_none());
        assert!(first.prepare(&Arc::new(vec![0; MAX_BYTES + 1])).is_none());
        // A hundred thousand text cells exceed 8 MiB. Both slots can be
        // occupied, but the next writer must fall back without waiting.
        let mut large = bytes.as_ref().clone();
        large.resize(9 * 1024 * 1024, b' ');
        let large = Arc::new(large);
        let mut pending = first.prepare(&large).unwrap();
        let mut another = first.prepare(&bytes).unwrap();
        assert!(first.prepare(&bytes).is_none());
        drop((&mut pending.0).await.unwrap().unwrap());
        drop((&mut another.0).await.unwrap().unwrap());
        let publish = || {
            let job = first.prepare(&bytes).unwrap();
            first.publish(&meta, "blob".into(), "digest".into(), job);
        };
        publish();
        let read = || second.decode_verified(&meta, "blob", "digest", &bytes);
        let (artifact, reused) = read().await.unwrap();
        assert!(reused);
        assert_eq!(artifact.revision, 3);
        assert!(!read().await.unwrap().1);
        for (tenant, key, digest) in [
            ("other", "blob", "digest"),
            ("t", "wrong", "digest"),
            ("t", "blob", "other"),
        ] {
            publish();
            let changed = ArtifactMeta {
                tenant_id: tenant.into(),
                ..meta.clone()
            };
            assert!(
                !second
                    .decode_verified(&changed, key, digest, &bytes)
                    .await
                    .unwrap()
                    .1
            );
        }
        for changed in [
            ArtifactMeta {
                version: 4,
                ..meta.clone()
            },
            ArtifactMeta {
                id: "other".into(),
                ..meta.clone()
            },
            ArtifactMeta {
                kind: ArtifactKind::Document,
                ..meta.clone()
            },
        ] {
            publish();
            assert!(second
                .decode_verified(&changed, "blob", "digest", &bytes)
                .await
                .is_err());
        }
        // A failed decode cannot poison an otherwise valid later read.
        let invalid = Arc::new(vec![0; MIN_BYTES]);
        first.publish(
            &meta,
            "blob".into(),
            "digest".into(),
            first.prepare(&invalid).unwrap(),
        );
        assert!(!read().await.unwrap().1);
        publish();
        drop(first);
        assert!(stream.0.borrow().next.is_some());
        drop(second);
        assert!(stream.0.borrow().next.is_none());
        // The final request can also disappear while a put is in progress.
        let a = stream.clone().begin();
        let b = stream.clone().begin();
        let job = a.prepare(&bytes).unwrap();
        drop(b);
        a.publish(&meta, "blob".into(), "digest".into(), job);
        assert!(stream.0.borrow().next.is_none());
    }
}
