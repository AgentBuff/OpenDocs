//! Convert between Excel cell notes and review metadata without trusting
//! imported authors, request IDs, timestamps, or @mentions.
use super::*;
use oo_xlsx::XlsxNote;
use std::collections::BTreeMap;

pub(crate) async fn import(
    tx: &mut sqlx::Transaction<'_, sqlx::Sqlite>,
    artifact_id: &str,
    user: &CurrentUser,
    model: &SpreadsheetModel,
    notes: &[XlsxNote],
) -> Result<(), AppError> {
    let now = Utc::now();
    for note in notes {
        let anchor = SpreadsheetReviewAnchor {
            version: 1,
            revision: 1,
            sheet_id: note.sheet_id.clone(),
            row: note.row,
            column: note.column,
        };
        if anchor.range(model).is_none() {
            return Err(AppError::BadRequest(
                "批注锚点必须位于有效单元格或合并区域左上角".into(),
            ));
        }
        validate_message(&note.text, &[])?;
        let thread_id = uuid::Uuid::new_v4().to_string();
        sqlx::query("INSERT INTO artifact_review_threads
            (thread_id,artifact_id,kind,state,author_id,anchor_json,anchor_context_json,base_revision,accept_transaction_id,created_at,updated_at)
            VALUES (?,?,'comment','open',?,?,'[]',1,?,?,?)")
            .bind(&thread_id).bind(artifact_id).bind(&user.id)
            .bind(serde_json::to_string(&anchor).map_err(|e|AppError::Internal(e.to_string()))?)
            .bind(uuid::Uuid::new_v4().to_string()).bind(now).bind(now).execute(&mut **tx).await?;
        sqlx::query(
            "INSERT INTO artifact_review_messages
            (message_id,thread_id,author_id,body,mentions_json,created_at) VALUES (?,?,?,?,'[]',?)",
        )
        .bind(uuid::Uuid::new_v4().to_string())
        .bind(thread_id)
        .bind(&user.id)
        .bind(&note.text)
        .bind(now)
        .execute(&mut **tx)
        .await?;
    }
    Ok(())
}

pub(crate) async fn export(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    revision: u64,
) -> Result<Vec<XlsxNote>, AppError> {
    let _guard = state.write_lock.lock().await?;
    authorize(state, user, id, Role::Owner).await?;
    // Reuse the review projection so private cells and invalid anchors never
    // leak through a second, unfiltered query.
    let Json(page) = list(State(state.clone()), user.clone(), Path(id.to_owned())).await?;
    if page.revision != revision {
        return Err(AppError::VersionConflict);
    }
    let mut cells = BTreeMap::<_, String>::new();
    for thread in page.threads {
        if thread.state != ReviewState::Open {
            continue;
        }
        let Some(ReviewAnchor::Spreadsheet(anchor)) = thread.anchor else {
            continue;
        };
        let text = cells
            .entry((anchor.sheet_id, anchor.row, anchor.column))
            .or_default();
        for message in thread.messages {
            if !text.is_empty() {
                text.push_str("\n\n");
            }
            text.push_str(&message.body);
            validate_message(text, &[])?;
        }
    }
    Ok(cells
        .into_iter()
        .map(|((sheet_id, row, column), text)| XlsxNote {
            sheet_id,
            row,
            column,
            text,
        })
        .collect())
}
