//! Keep the exact policy used to project the workbook. A later policy read
//! cannot certify bytes computed with earlier permissions. Linked inputs are
//! checked together with the destination before sending the result.
use super::*;
use crate::spreadsheet_protection::{self, Policy};
use crate::write_lock::WriteGuard;

#[derive(Default)]
pub(crate) struct OutputAccess {
    pub(crate) policy: Policy,
    pub(crate) sources: SourceAccess,
}

#[derive(Default)]
pub(crate) struct SourceAccess(Vec<(ArtifactMeta, (i64, i64, Role))>);

impl SourceAccess {
    pub(crate) fn record(&mut self, meta: ArtifactMeta, policy: &Policy) -> Result<(), AppError> {
        self.0
            .push((meta, policy.access_scope().ok_or(AppError::Forbidden)?));
        Ok(())
    }
}

impl OutputAccess {
    pub(crate) async fn load(
        state: &AppState,
        user: &CurrentUser,
        id: &str,
        historical: Option<i64>,
    ) -> Result<(ArtifactMeta, ArtifactEnvelope, Self), AppError> {
        let (meta, mut artifact) = if let Some(version) = historical {
            let meta = authorize(state, user, id, Role::Editor).await?;
            let snapshot = document_support::load_snapshot(state, user, id, version).await?;
            if snapshot.artifact.payload.kind() != meta.kind {
                return Err(AppError::Internal("历史版本类型与当前文件不一致".into()));
            }
            (meta, snapshot.artifact)
        } else {
            load_canonical_artifact(state, user, id).await?
        };
        let mut access = Self::default();
        if let ArtifactPayload::Spreadsheet(model) = &mut artifact.payload {
            access.policy = spreadsheet_protection::restrictions(state, user, &meta)
                .await?
                .include_merges(model);
            // Current row coordinates cannot be projected onto old content.
            if historical.is_some() && access.policy.hidden() {
                return Err(AppError::Forbidden);
            }
            access.policy.mask(model);
        }
        Ok((meta, artifact, access))
    }

    // Called under the shared writer guard, after rendering. No blob reads,
    // formula evaluation or file conversion occur inside this check.
    pub(crate) async fn verify(
        &self,
        _guard: &WriteGuard<'_>,
        state: &AppState,
        user: &CurrentUser,
        meta: &ArtifactMeta,
        min: Role,
        copy: bool,
    ) -> Result<ArtifactMeta, AppError> {
        let current = authorize(state, user, &meta.id, min).await?;
        if copy {
            crate::artifact_security::require_copy(state, user, &current).await?;
        }
        if current.kind != meta.kind || current.owner_id != meta.owner_id {
            return Err(AppError::VersionConflict);
        }
        if current.kind == ArtifactKind::Spreadsheet {
            verify_sheet(
                state,
                user,
                &current,
                meta.version,
                self.policy.access_scope(),
            )
            .await?;
        }
        for (source, scope) in &self.sources.0 {
            // A denied or removed source must not reveal its ID or revision.
            let result = async {
                let live = authorize(state, user, &source.id, Role::Viewer).await?;
                crate::artifact_security::require_copy(state, user, &live).await?;
                if live.owner_id != source.owner_id {
                    return Err(AppError::VersionConflict);
                }
                verify_sheet(state, user, &live, source.version, Some(*scope)).await
            }
            .await;
            match result {
                Err(AppError::NotFound(_) | AppError::Forbidden) => {
                    return Err(AppError::VersionConflict)
                }
                other => other?,
            }
        }
        Ok(current)
    }
}

async fn verify_sheet(
    state: &AppState,
    user: &CurrentUser,
    current: &ArtifactMeta,
    revision: i64,
    scope: Option<(i64, i64, Role)>,
) -> Result<(), AppError> {
    // First-writer attribution can change on a content commit without
    // changing the protection version. Check both counters and the role.
    if current.kind != ArtifactKind::Spreadsheet || current.version != revision {
        return Err(AppError::VersionConflict);
    }
    // Do not decode the entire roster or replay collection receipts while
    // holding the writer lock. We only need the versions read by Policy.
    let counters: Option<(i64, i64)> = sqlx::query_as(
        "SELECT COALESCE(p.version,0), COALESCE(s.version,0)
         FROM artifacts a LEFT JOIN spreadsheet_protections p ON a.id=p.artifact_id
         LEFT JOIN artifact_security s ON a.id=s.artifact_id WHERE a.id=?",
    )
    .bind(&current.id)
    .fetch_optional(&state.pool)
    .await?;
    let role = effective_role(state, user, current).await?;
    if scope.is_none() || counters.map(|(p, s)| (p, s, role)) != scope {
        return Err(AppError::VersionConflict);
    }
    Ok(())
}
