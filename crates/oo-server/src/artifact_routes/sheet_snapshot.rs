//! A writer can advance the workbook between blob verification and resolution of
//! row permissions. Discard that pair. Only a client that pinned its protection
//! version can follow a newer revision within this GET, at most once.
use super::*;
use std::time::Duration;

fn record(outcome: &'static str) {
    if std::env::var_os("OO_SHEET_PROFILE").as_deref() == Some("1".as_ref()) {
        eprintln!("SHEET_SNAPSHOT {outcome}");
    }
}

pub(super) async fn project(
    state: &AppState,
    heads: &LiveHeads,
    user: &CurrentUser,
    mut meta: ArtifactMeta,
    mut blobs: db::ArtifactBlobKeys,
    expected: Option<i64>,
) -> Result<(ArtifactEnvelope, bool), AppError> {
    let mut retried = false;
    loop {
        let head = heads.read(state, &meta, &blobs).await?;
        let original = head.artifact();
        let ArtifactPayload::Spreadsheet(model) = &original.payload else {
            return Err(AppError::Internal("工作簿数据类型不一致".into()));
        };
        let policy = crate::spreadsheet_protection::read(state, &meta.id).await?;
        let observed = policy.workbook_revision();
        let protection = policy.version();
        // Decide on the original policy, before for_head removes owner restrictions.
        // Never infer permission to persist from the visible cells in a projection.
        let offline_owner = user.id == meta.owner_id
            && !state.enforce_watermark
            && !policy.protected()
            && !model
                .sheets
                .iter()
                .any(oo_spreadsheet::collection::contains_form);
        let policy = policy.for_head(state, user, &meta).await?;
        if expected.is_some_and(|v| v != protection) {
            record("protection_changed");
            return Err(AppError::VersionConflict);
        }
        if let Some(policy) = policy {
            let payload =
                ArtifactPayload::Spreadsheet(policy.include_merges(model).projected_copy(model));
            if retried {
                record("recovered");
            }
            return Ok((
                ArtifactEnvelope {
                    format: original.format.clone(),
                    schema_version: original.schema_version,
                    artifact_id: original.artifact_id.clone(),
                    revision: original.revision,
                    kind: original.kind,
                    payload,
                },
                offline_owner,
            ));
        }
        drop(head);
        if retried || expected.is_none() {
            record("revision_conflict");
            return Err(AppError::VersionConflict);
        }
        retried = true;
        record("retry");
        // Wait only on a known local burst and never take the writer lock.
        // A single commit or an external update needs no delay.
        let updates = heads.sheet_updates(&meta);
        if let Some(cursor) = updates.pending_publication(observed as u64) {
            let _ =
                tokio::time::timeout(Duration::from_millis(120), updates.newer_than(cursor)).await;
        }
        let (next, keys) = authorized_head(state, user, &meta.id, Role::Viewer).await?;
        if next.kind != meta.kind
            || next.tenant_id != meta.tenant_id
            || next.owner_id != meta.owner_id
            || next.version < observed
        {
            record("revision_conflict");
            return Err(AppError::VersionConflict);
        }
        meta = next;
        blobs = keys;
    }
}
