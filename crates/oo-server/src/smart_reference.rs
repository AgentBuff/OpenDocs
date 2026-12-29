//! Validate newly assigned members and record links at the commit boundary.
//! Existing dangling references never grant access and must not block unrelated edits.
use crate::{
    artifact_routes::load_canonical_artifact, artifact_security, auth::CurrentUser,
    error::AppError, spreadsheet_protection, AppState,
};
use oo_schema::{
    ArtifactPayload, SheetVisibility, SmartFieldKind, SmartRelation, SpreadsheetModel,
};
use std::collections::{HashMap, HashSet};

#[derive(Default)]
pub(crate) struct References {
    members: HashMap<String, usize>,
    links: HashMap<String, usize>,
}

pub(crate) fn capture(model: &SpreadsheetModel) -> References {
    let mut result = References::default();
    for sheet in &model.sheets {
        let Some(table) = &sheet.metadata.smart_table else {
            continue;
        };
        if !table
            .fields
            .iter()
            .any(|f| matches!(f.kind, SmartFieldKind::Member | SmartFieldKind::Relation))
        {
            continue;
        }
        for cell in &sheet.cells {
            if cell.row == 0 {
                continue;
            }
            let Some(value) = cell
                .value
                .as_ref()
                .and_then(|v| v.as_str())
                .filter(|v| !v.is_empty())
            else {
                continue;
            };
            let counts = match table
                .fields
                .get(cell.column as usize)
                .map(|field| field.kind)
            {
                Some(SmartFieldKind::Member) => &mut result.members,
                Some(SmartFieldKind::Relation) => &mut result.links,
                _ => continue,
            };
            *counts.entry(value.to_owned()).or_default() += 1;
        }
    }
    result
}

impl References {
    pub(crate) async fn check(
        self,
        state: &AppState,
        user: &CurrentUser,
        id: &str,
        model: &SpreadsheetModel,
    ) -> Result<(), AppError> {
        let next = capture(model);
        let members: Vec<_> = next
            .members
            .iter()
            .filter(|(key, count)| self.members.get(*key).unwrap_or(&0) < *count)
            .map(|(key, _)| key)
            .collect();
        if !members.is_empty() {
            let member_ids = serde_json::to_string(&members)
                .map_err(|error| AppError::Internal(error.to_string()))?;
            let valid: bool = sqlx::query_scalar(
                "SELECT NOT EXISTS(SELECT 1 FROM json_each(?) m WHERE
                (NOT EXISTS(SELECT 1 FROM artifacts WHERE id=? AND owner_id=m.value)
                AND NOT EXISTS(SELECT 1 FROM artifact_effective_collaborators WHERE artifact_id=? AND user_id=m.value))
                OR (? AND NOT EXISTS(SELECT 1 FROM organization_directory WHERE user_id=m.value)))"
            ).bind(member_ids).bind(id).bind(id).bind(state.require_directory_member)
             .fetch_one(&state.pool).await?;
            if !valid {
                return Err(AppError::BadRequest("请重新选择有权访问本表的成员".into()));
            }
        }
        let mut books = HashMap::new();
        for (value, count) in &next.links {
            if self.links.get(value).unwrap_or(&0) >= count {
                continue;
            }
            let link = SmartRelation::parse(value).ok_or(AppError::Forbidden)?;
            books.entry(link.book).or_insert_with(Vec::new).push(link);
        }
        if books.len() > 16 {
            return Err(AppError::BadRequest(
                "每次最多关联 16 个工作簿，请分批提交".into(),
            ));
        }
        for (book, links) in books {
            if book == id || verify(state, user, book, &links).await.is_err() {
                // A nonexistent, inaccessible or changed source has the same response.
                return Err(AppError::BadRequest(
                    "关联记录不可用或版本已变更，请重新选择".into(),
                ));
            }
        }
        Ok(())
    }
}

async fn verify(
    state: &AppState,
    user: &CurrentUser,
    book: &str,
    links: &[SmartRelation<'_>],
) -> Result<(), AppError> {
    let (meta, artifact) = load_canonical_artifact(state, user, book).await?;
    artifact_security::require_copy(state, user, &meta).await?;
    spreadsheet_protection::require_full_view(state, user, &meta).await?;
    let ArtifactPayload::Spreadsheet(source) = artifact.payload else {
        return Err(AppError::Forbidden);
    };
    let mut required = HashSet::new();
    for link in links {
        if link.revision != artifact.revision {
            return Err(AppError::Forbidden);
        }
        required.insert((link.sheet, link.row));
    }
    for (index, sheet) in source.sheets.iter().enumerate() {
        if sheet.metadata.visibility != SheetVisibility::Visible
            || sheet.metadata.smart_table.is_none()
        {
            continue;
        }
        for cell in &sheet.cells {
            if cell.value.as_ref().is_some_and(|v| !v.is_null() && v != "") {
                required.remove(&(index, cell.row));
            }
        }
    }
    if !required.is_empty() {
        return Err(AppError::Forbidden);
    }
    Ok(())
}
