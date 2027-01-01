//! Only explicit picks create a discussion. Pasting or importing an @-string,
//! replaying history and recalculating formulas must never notify anyone.
use super::*;
use crate::artifact_routes::effective_role;
use crate::auth::ActiveMember;
use crate::db::ArtifactMeta;
use oo_spreadsheet::SpreadsheetCommand;

#[derive(Serialize, sqlx::FromRow)]
#[serde(rename_all = "camelCase")]
pub struct Person {
    id: String,
    name: String,
    department: Option<String>,
}

pub(crate) struct Selection {
    pub recipients: Vec<String>,
    pub members: Option<Vec<ActiveMember>>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Target {
    sheet_id: String,
    row: u32,
    column: u32,
}

pub async fn candidates(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    headers: HeaderMap,
    Json(target): Json<Target>,
) -> Result<Json<Vec<Person>>, AppError> {
    let meta = require_comment(&state, &user, &id).await?;
    if meta.kind != ArtifactKind::Spreadsheet {
        return Err(AppError::Forbidden);
    }
    let members = state.oidc.active_members(&headers, &user).await?;
    let _guard = state.write_lock.lock().await?;
    let (meta, artifact) = load_canonical_artifact(&state, &user, &id).await?;
    let ArtifactPayload::Spreadsheet(model) = artifact.payload else {
        return Err(AppError::Forbidden);
    };
    let anchor = SpreadsheetReviewAnchor {
        version: 1,
        revision: artifact.revision,
        sheet_id: target.sheet_id,
        row: target.row,
        column: target.column,
    };
    let policy = crate::spreadsheet_protection::restrictions(&state, &user, &meta)
        .await?
        .include_merges(&model);
    Ok(Json(
        eligible(&state, &user, &meta, &model, &anchor, &policy, members).await?,
    ))
}

async fn eligible(
    state: &AppState,
    user: &CurrentUser,
    meta: &ArtifactMeta,
    model: &SpreadsheetModel,
    anchor: &SpreadsheetReviewAnchor,
    policy: &crate::spreadsheet_protection::Policy,
    members: Option<Vec<ActiveMember>>,
) -> Result<Vec<Person>, AppError> {
    let range = anchor
        .range(model)
        .ok_or_else(|| AppError::BadRequest("请选择有效的单元格".into()))?;
    if policy.private_range(&anchor.sheet_id, range)
        || !policy.can_edit_range(&anchor.sheet_id, range)
        || !crate::artifact_security::can_comment(state, user, meta).await?
    {
        return Err(AppError::Forbidden);
    }
    let role = effective_role(state, user, meta).await?;
    // Match the sharing panel even on a public column of a private workbook.
    // The owner remains reachable without disclosing the other respondents.
    let include_direct = role == Role::Editor && !policy.has_private();
    let rows=sqlx::query_as::<_,Person>(
        "WITH allowed(uid) AS (
           SELECT owner_id FROM artifacts WHERE id=?1
           UNION SELECT c.user_id FROM artifact_effective_collaborators c
           WHERE c.artifact_id=?1 AND (?3 OR (?4 AND EXISTS(
             SELECT 1 FROM artifact_collaborators d WHERE d.artifact_id=?1 AND d.user_id=c.user_id)))
         )
         SELECT a.uid AS id, COALESCE(d.display_name,a.uid) AS name,d.department_name AS department
         FROM allowed a LEFT JOIN organization_directory d ON d.user_id=a.uid
           AND d.organization_id=(SELECT organization_id FROM organization_directory WHERE user_id=?2)
         WHERE a.uid<>?2 ORDER BY name,id")
        .bind(&meta.id).bind(&user.id).bind(role==Role::Owner).bind(include_direct)
        .fetch_all(&state.pool).await?;
    let active = members.map(|items| {
        items
            .into_iter()
            .map(|m| (m.user_id.clone(), m.display_name()))
            .collect::<HashMap<_, _>>()
    });
    let raw = crate::spreadsheet_protection::read(state, &meta.id).await?;
    let pivot = model
        .sheets
        .iter()
        .find(|s| s.id == anchor.sheet_id)
        .is_some_and(|sheet| {
            sheet.metadata.pivots.iter().any(|p| {
                let r = p.output;
                r.start_row <= range.end_row
                    && range.start_row <= r.end_row
                    && r.start_column <= range.end_column
                    && range.start_column <= r.end_column
            })
        });
    Ok(rows
        .into_iter()
        .filter_map(|mut p| {
            if validate_identifier(&p.id, "mention").is_err()
                || (p.id != meta.owner_id
                    && !raw.mention_visible(&p.id, &anchor.sheet_id, range, pivot))
            {
                return None;
            }
            if let Some(active) = &active {
                let name = active.get(&p.id)?;
                if p.name == p.id {
                    p.name = name.clone();
                }
            }
            Some(p)
        })
        .collect())
}

fn includes(text: &str, id: &str) -> bool {
    let part = |b: u8| b.is_ascii_alphanumeric() || matches!(b, b'-' | b'.' | b'_');
    text.match_indices('@').any(|(i, _)| {
        let before = text[..i].bytes().next_back();
        !before.is_some_and(|c| part(c) || c == b'@')
            && text[i + 1..]
                .strip_prefix(id)
                .is_some_and(|rest| !rest.bytes().next().is_some_and(part))
    })
}

pub(crate) struct Notice {
    anchor: SpreadsheetReviewAnchor,
    body: String,
    recipients: Vec<String>,
}

impl Selection {
    pub(crate) async fn prepare(
        self,
        state: &AppState,
        user: &CurrentUser,
        meta: &ArtifactMeta,
        model: &SpreadsheetModel,
        policy: &crate::spreadsheet_protection::Policy,
        command: SpreadsheetCommand,
    ) -> Result<Notice, AppError> {
        let invalid = || AppError::BadRequest("仅支持在单个文本单元格中提及已选成员".into());
        let SpreadsheetCommand::SetCell {
            sheet_id,
            row,
            column,
            value: Some(serde_json::Value::String(text)),
            formula: None,
            ..
        } = command
        else {
            return Err(invalid());
        };
        let recipients = self.recipients;
        if recipients.is_empty() || recipients.len() > MAX_MENTIONS {
            return Err(invalid());
        }
        let body = recipients
            .iter()
            .map(|id| format!("@{id}"))
            .collect::<Vec<_>>()
            .join(" ")
            + " 请查看此单元格";
        validate_message(&body, &recipients)?;
        if recipients.iter().any(|id| !includes(&text, id)) {
            return Err(invalid());
        }
        let anchor = SpreadsheetReviewAnchor {
            version: 1,
            revision: meta.version as u64 + 1,
            sheet_id,
            row,
            column,
        };
        let people = eligible(state, user, meta, model, &anchor, policy, self.members).await?;
        if recipients
            .iter()
            .any(|id| !people.iter().any(|p| &p.id == id))
        {
            return Err(AppError::BadRequest(
                "提及的成员已无权查看此单元格，请重新选择或删除提及".into(),
            ));
        }
        Ok(Notice {
            anchor,
            body,
            recipients,
        })
    }
}

impl Notice {
    pub(crate) async fn commit(
        self,
        tx: &mut sqlx::Transaction<'_, sqlx::Sqlite>,
        id: &str,
        author: &str,
    ) -> Result<(), sqlx::Error> {
        let now = Utc::now();
        let thread = uuid::Uuid::new_v4().to_string();
        let encode = |e: serde_json::Error| sqlx::Error::Protocol(e.to_string());
        sqlx::query("INSERT INTO artifact_review_threads
            (thread_id,artifact_id,kind,state,author_id,anchor_json,anchor_context_json,base_revision,accept_transaction_id,created_at,updated_at)
            VALUES (?,?,'comment','open',?,?,'[]',?,?,?,?)")
            .bind(&thread).bind(id).bind(author)
            .bind(serde_json::to_string(&self.anchor).map_err(encode)?).bind(self.anchor.revision as i64)
            .bind(uuid::Uuid::new_v4().to_string()).bind(now).bind(now).execute(&mut **tx).await?;
        sqlx::query("INSERT INTO artifact_review_messages (message_id,thread_id,author_id,body,mentions_json,created_at) VALUES (?,?,?,?,?,?)")
            .bind(uuid::Uuid::new_v4().to_string()).bind(thread).bind(author).bind(self.body)
            .bind(serde_json::to_string(&self.recipients).map_err(encode)?).bind(now)
            .execute(&mut **tx).await?;
        Ok(())
    }
}
