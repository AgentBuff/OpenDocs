//! Resolve cross-workbook dependencies with the requesting principal, including
//! on indirect edges. Nothing from a source workbook is cached in a destination.
use crate::{
    artifact_routes::{load_canonical_artifact, OutputAccess, SourceAccess},
    artifact_security,
    auth::CurrentUser,
    db::ArtifactMeta,
    error::AppError,
    spreadsheet_protection::{self, Policy},
    AppState,
};
use oo_schema::{ArtifactPayload, SpreadsheetModel};
use oo_spreadsheet::imports::{ImportPlan, LinkedGrid};

pub(crate) async fn linked_grid(
    state: &AppState,
    user: &CurrentUser,
    meta: &ArtifactMeta,
    model: &SpreadsheetModel,
    access: &mut OutputAccess,
) -> Result<Option<LinkedGrid>, AppError> {
    let plan = ImportPlan::scan(model);
    if !plan.has_arrays() && plan.sources().is_empty() {
        return Ok(None);
    }
    let mut resolver = Resolver {
        state,
        user,
        path: vec![meta.id.clone()],
        remaining: 16,
        sources: &mut access.sources,
    };
    Ok(Some(
        resolver.resolve(plan, model.clone(), &access.policy).await,
    ))
}

struct Resolver<'a> {
    state: &'a AppState,
    user: &'a CurrentUser,
    path: Vec<String>,
    remaining: usize,
    sources: &'a mut SourceAccess,
}

impl Resolver<'_> {
    async fn read(&mut self, id: &str) -> Result<(SpreadsheetModel, Policy), AppError> {
        let (meta, artifact) = load_canonical_artifact(self.state, self.user, id).await?;
        artifact_security::require_copy(self.state, self.user, &meta).await?;
        let ArtifactPayload::Spreadsheet(mut model) = artifact.payload else {
            return Err(AppError::Forbidden);
        };
        let policy = spreadsheet_protection::restrictions(self.state, self.user, &meta)
            .await?
            .include_merges(&model);
        policy.mask(&mut model);
        self.sources.record(meta, &policy)?;
        Ok((model, policy))
    }

    async fn resolve(
        &mut self,
        mut plan: ImportPlan,
        model: SpreadsheetModel,
        policy: &Policy,
    ) -> LinkedGrid {
        for id in plan.sources() {
            if self.remaining == 0 || self.path.len() > 8 {
                break;
            }
            if self.path.contains(&id) {
                continue;
            }
            self.remaining -= 1;
            // Missing, denied and cyclic dependencies all leave the binding
            // absent. The caller sees #REF! without metadata about another file.
            let Ok((source, access)) = self.read(&id).await else {
                continue;
            };
            self.path.push(id.clone());
            let linked = Box::pin(self.resolve(ImportPlan::scan(&source), source, &access)).await;
            self.path.pop();
            plan.bind(&id, &linked, |sheet, range| {
                access.can_view_range(sheet, range)
            });
        }
        plan.finish(model, |sheet, range| policy.can_view_range(sheet, range))
    }
}
