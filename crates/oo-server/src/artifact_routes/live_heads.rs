//! Multiple participants can observe the same immutable spreadsheet revision.
//! Only share its decoded, validated representation. Do not memoize access,
//! policy, masked responses, or the result of checking the registered blob.
use super::*;
use std::sync::{Arc, Mutex, Weak};
use tokio::sync::OnceCell;

#[derive(PartialEq, Eq, Hash)]
struct Key {
    tenant: String,
    id: String,
    revision: i64,
    snapshot: String,
    checksum: String,
}

type Slot = OnceCell<ArtifactEnvelope>;

/// Router-local weak references. Closing the last stream/request releases the
/// plaintext immediately, including when a stream advances to a newer version.
#[derive(Default, Clone)]
pub struct LiveHeads {
    slots: Arc<Mutex<HashMap<Key, Weak<Slot>>>>,
    updates: super::sheet_updates::SheetUpdates,
}

pub(crate) struct Head(Arc<Slot>);

impl Head {
    pub(crate) fn artifact(&self) -> &ArtifactEnvelope {
        self.0.get().expect("only initialized heads are published")
    }
}

impl LiveHeads {
    pub(crate) fn sheet_updates(&self, meta: &ArtifactMeta) -> super::sheet_updates::Updates {
        self.updates.channel(&meta.tenant_id, &meta.id)
    }

    fn slot(&self, key: Key) -> Arc<Slot> {
        let mut slots = self.slots.lock().unwrap_or_else(|e| e.into_inner());
        if let Some(live) = slots.get(&key).and_then(Weak::upgrade) {
            return live;
        }
        slots.retain(|_, v| v.strong_count() != 0);
        let slot = Arc::new(OnceCell::new());
        slots.insert(key, Arc::downgrade(&slot));
        slot
    }

    /// The caller authorizes this exact head first. Even concurrent readers
    /// independently verify storage ownership, size and checksum before joining.
    pub(crate) async fn read(
        &self,
        state: &AppState,
        meta: &ArtifactMeta,
        blobs: &db::ArtifactBlobKeys,
    ) -> Result<Head, AppError> {
        let (bytes, checksum) =
            verified_object(state, &meta.id, &blobs.snapshot_key, "snapshot").await?;
        let shared = meta.kind == ArtifactKind::Spreadsheet;
        let slot = if shared {
            self.slot(Key {
                tenant: meta.tenant_id.clone(),
                id: meta.id.clone(),
                revision: meta.version,
                snapshot: blobs.snapshot_key.clone(),
                checksum,
            })
        } else {
            Arc::new(OnceCell::new())
        };
        slot.get_or_try_init(|| async move {
            if shared && bytes.len() >= 128 * 1024 {
                let meta = meta.clone();
                tokio::task::spawn_blocking(move || decode_head(&meta, &bytes))
                    .await
                    .map_err(|_| AppError::Internal("读取表格失败".into()))?
            } else {
                decode_head(meta, &bytes)
            }
        })
        .await?;
        Ok(Head(slot))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn scope_is_local_to_router_tenant_artifact_revision_and_verified_blob() {
        let heads = LiveHeads::default();
        let key = || Key {
            tenant: "t".into(),
            id: "s".into(),
            revision: 2,
            snapshot: "s/2".into(),
            checksum: "digest".into(),
        };
        let live = heads.slot(key());
        assert!(Arc::ptr_eq(&live, &heads.clone().slot(key())));
        assert!(!Arc::ptr_eq(&live, &LiveHeads::default().slot(key())));
        for distinct in [
            Key {
                tenant: "other".into(),
                ..key()
            },
            Key {
                id: "other".into(),
                ..key()
            },
            Key {
                revision: 3,
                ..key()
            },
            Key {
                snapshot: "s/3".into(),
                ..key()
            },
            Key {
                checksum: "different".into(),
                ..key()
            },
        ] {
            assert!(!Arc::ptr_eq(&live, &heads.slot(distinct)));
        }
        let weak = Arc::downgrade(&live);
        drop(live);
        assert!(weak.upgrade().is_none());
    }
}
