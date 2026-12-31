//! Narrow, authenticated submission links. Link permissions are distinct from
//! file sharing. Only server-generated grid commands can use a link.
mod reminders;
use crate::{
    artifact_routes::{authorize, load_canonical_artifact, read_head, Role},
    auth::CurrentUser,
    db::{self, ArtifactKind},
    error::AppError,
    request_context, spreadsheet_support, AppState,
};
use axum::{
    extract::{Path, State},
    http::{HeaderMap, StatusCode},
    Json,
};
use chrono::{DateTime, Utc};
use oo_protocol::{
    ArtifactCommandEnvelope, CommandRecord, TransactionOrigin, CURRENT_PROTOCOL_VERSION,
};
use oo_schema::{ArtifactEnvelope, ArtifactPayload, SheetModel, SpreadsheetModel};
use oo_spreadsheet::{
    collection::{self, Form},
    SpreadsheetCommand,
};
pub(crate) use reminders::flush_due;
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use uuid::Uuid;

pub async fn private_response(mut response: axum::response::Response) -> axum::response::Response {
    response.headers_mut().insert(
        axum::http::header::CACHE_CONTROL,
        axum::http::HeaderValue::from_static("private, no-store"),
    );
    response
}

#[derive(sqlx::FromRow)]
struct Link {
    id: String,
    artifact_id: String,
    sheet_id: String,
    version: i64,
    access_json: String,
}
#[derive(Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Access {
    published: bool,
    once: bool,
    deadline: Option<DateTime<Utc>>,
    allowed: Vec<String>,
    #[serde(default)]
    allow_edit: bool,
    #[serde(default)]
    notify_owner: bool,
    #[serde(default)]
    reminder: Option<reminders::Reminder>,
}
impl Link {
    fn access(&self) -> Result<Access, AppError> {
        serde_json::from_str(&self.access_json)
            .map_err(|_| AppError::Internal("收集权限损坏".into()))
    }
    fn sheet<'a>(&self, model: &'a SpreadsheetModel) -> Result<&'a SheetModel, AppError> {
        model
            .sheets
            .iter()
            .find(|s| s.id == self.sheet_id)
            .ok_or(AppError::VersionConflict)
    }
    async fn count(&self, state: &AppState, who: Option<&str>) -> Result<i64, AppError> {
        Ok(sqlx::query_scalar(
            "SELECT count(*) FROM collection_receipts WHERE form_id=? AND (? IS NULL OR user_id=?)",
        )
        .bind(&self.id)
        .bind(who)
        .bind(who)
        .fetch_one(&state.pool)
        .await?)
    }
}

pub(crate) enum Update {
    Configure {
        form_id: String,
        sheet: String,
        version: i64,
        access: String,
    },
    Answer {
        form_id: String,
        version: i64,
        row: u32,
        edit: Option<(String, i64)>,
        notify: bool,
    },
}
impl Update {
    pub(crate) async fn commit(
        &self,
        tx: &mut sqlx::SqliteConnection,
        commit: &db::ArtifactTransactionCommit<'_>,
    ) -> Result<bool, sqlx::Error> {
        match self {
            Self::Configure {
                form_id,
                sheet,
                version,
                access,
            } => {
                let changed = if *version == 0 {
                    sqlx::query("INSERT INTO spreadsheet_collections(id,artifact_id,sheet_id,version,access_json) VALUES(?,?,?,1,?)")
                      .bind(form_id).bind(commit.id).bind(sheet).bind(access).execute(&mut *tx).await?
                } else {
                    sqlx::query("UPDATE spreadsheet_collections SET artifact_id=?,sheet_id=?,version=version+1,access_json=? WHERE id=? AND version=?")
                      .bind(commit.id).bind(sheet).bind(access).bind(form_id).bind(version).execute(&mut *tx).await?
                };
                if changed.rows_affected() != 1 {
                    return Ok(false);
                }
                reminders::configure(tx, form_id, commit.id).await?;
            }
            Self::Answer {
                form_id,
                version,
                row,
                edit,
                notify,
            } => {
                if let Some((response_id, revision)) = edit {
                    let changed=sqlx::query("UPDATE collection_receipts SET revision=revision+1
                        WHERE form_id=? AND response_id=? AND user_id=? AND row_no=? AND revision=?
                        AND EXISTS (SELECT 1 FROM spreadsheet_collections WHERE id=? AND artifact_id=? AND version=?)")
                        .bind(form_id).bind(response_id).bind(commit.author_id).bind(*row).bind(revision)
                        .bind(form_id).bind(commit.id).bind(version).execute(&mut *tx).await?;
                    if changed.rows_affected() != 1 {
                        return Ok(false);
                    }
                    sqlx::query("INSERT INTO collection_edits(form_id,transaction_id,response_id) VALUES(?,?,?)")
                        .bind(form_id).bind(commit.transaction_id).bind(response_id).execute(&mut *tx).await?;
                } else {
                    let changed=sqlx::query("INSERT INTO collection_receipts(form_id,transaction_id,user_id,row_no)
                        SELECT id,?,?,? FROM spreadsheet_collections WHERE id=? AND artifact_id=? AND version=?")
                        .bind(commit.transaction_id).bind(commit.author_id).bind(*row).bind(form_id).bind(commit.id).bind(version).execute(&mut *tx).await?;
                    if changed.rows_affected() != 1 {
                        return Ok(false);
                    }
                    sqlx::query("DELETE FROM artifact_notifications WHERE form_id=? AND recipient=? AND event='collectionReminder'")
                        .bind(form_id).bind(commit.author_id).execute(&mut *tx).await?;
                }
                if *notify {
                    let event = if edit.is_some() {
                        "collectionEdit"
                    } else {
                        "collectionAnswer"
                    };
                    sqlx::query("INSERT INTO artifact_notifications(recipient,artifact_id,event,created_at,grant_actor,form_id)
                        SELECT owner_id,id,?,?,?,? FROM artifacts WHERE id=? AND owner_id<>?")
                        .bind(event).bind(Utc::now()).bind(commit.author_id).bind(form_id).bind(commit.id).bind(commit.author_id).execute(&mut *tx).await?;
                }
            }
        }
        Ok(true)
    }
}
async fn bound(state: &AppState, id: &str) -> Result<Option<Link>, AppError> {
    Ok(
        sqlx::query_as("SELECT * FROM spreadsheet_collections WHERE artifact_id=?")
            .bind(id)
            .fetch_optional(&state.pool)
            .await?,
    )
}
async fn by_id(state: &AppState, id: &str) -> Result<Link, AppError> {
    sqlx::query_as("SELECT * FROM spreadsheet_collections WHERE id=?")
        .bind(id)
        .fetch_optional(&state.pool)
        .await?
        .ok_or_else(|| AppError::NotFound("收集链接不存在".into()))
}
pub(crate) async fn result_sheet(state: &AppState, id: &str) -> Result<Option<String>, AppError> {
    Ok(
        sqlx::query_scalar("SELECT sheet_id FROM spreadsheet_collections WHERE artifact_id=?")
            .bind(id)
            .fetch_optional(&state.pool)
            .await?,
    )
}
fn grid(snapshot: &ArtifactEnvelope) -> Result<&SpreadsheetModel, AppError> {
    match &snapshot.payload {
        ArtifactPayload::Spreadsheet(m) => Ok(m),
        _ => Err(AppError::BadRequest("仅电子表格支持关联收集表".into())),
    }
}
// Caller must already have checked the collection grant. This head is never
// returned on the invitation endpoint, including on transaction replay.
async fn head(state: &AppState, id: &str) -> Result<ArtifactEnvelope, AppError> {
    let (meta, blobs) = db::get_artifact_head(&state.pool, id)
        .await?
        .ok_or(AppError::Forbidden)?;
    Ok(read_head(state, meta, blobs).await?.1)
}
pub(crate) async fn check_candidate(
    state: &AppState,
    id: &str,
    after: &SpreadsheetModel,
) -> Result<(), AppError> {
    if let Some(link) = bound(state, id).await? {
        let current = head(state, id).await?;
        if link.sheet(grid(&current)?)? != link.sheet(after)? {
            return Err(AppError::BadRequest(
                "收集结果由收集表自动维护，请复制到普通工作表后编辑".into(),
            ));
        }
    }
    Ok(())
}
async fn owner(state: &AppState, user: &CurrentUser, id: &str) -> Result<(), AppError> {
    if authorize(state, user, id, Role::Owner).await?.kind != ArtifactKind::Spreadsheet {
        return Err(AppError::BadRequest("仅电子表格支持收集表".into()));
    }
    Ok(())
}
async fn management(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
) -> Result<Json<Value>, AppError> {
    owner(state, user, id).await?;
    let (_, snapshot) = load_canonical_artifact(state, user, id).await?;
    let mut body = json!({"revision":snapshot.revision,"current":null,"sources":[]});
    if let Some(link) = bound(state, id).await? {
        let sheet = link.sheet(grid(&snapshot)?)?;
        let form = collection::read(sheet).map_err(AppError::Internal)?;
        body["current"] = json!({"id":link.id,"sheetId":sheet.id,"sheetName":sheet.name,"version":link.version,
            "access":link.access()?,"count":link.count(state,None).await?,"statistics":form.statistics(sheet),"form":form});
    } else {
        let sources:Vec<(String,String,i64,i64)>=sqlx::query_as(
            "SELECT l.id,a.title,l.version,(SELECT count(*) FROM collection_receipts r WHERE r.form_id=l.id)
             FROM spreadsheet_collections l JOIN artifacts a ON a.id=l.artifact_id
             WHERE a.owner_id=? AND a.tenant_id=? AND a.id<>? ORDER BY a.updated_at DESC")
            .bind(&user.id).bind(&user.tenant_id).bind(id).fetch_all(&state.pool).await?;
        body["sources"]=Value::Array(sources.into_iter().map(|(id,title,version,count)|json!({"id":id,"title":title,"version":version,"count":count})).collect());
    }
    Ok(Json(body))
}
pub async fn manage(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
) -> Result<Json<Value>, AppError> {
    let _guard = state.write_lock.lock().await;
    management(&state, &user, &id).await
}

fn transaction(headers: &HeaderMap) -> Result<String, AppError> {
    let tx = request_context::transaction_id(headers)?;
    if tx.is_empty() || tx.len() > 128 {
        return Err(AppError::BadRequest("无效事务编号".into()));
    }
    Ok(tx)
}
async fn commit(
    state: &AppState,
    user: &CurrentUser,
    snapshot: ArtifactEnvelope,
    tx: String,
    commands: Vec<SpreadsheetCommand>,
    update: Update,
) -> Result<(), AppError> {
    let envelope = ArtifactCommandEnvelope {
        protocol_version: CURRENT_PROTOCOL_VERSION,
        transaction_id: tx.clone(),
        intent_id: tx,
        actor_id: "collection".into(),
        artifact_id: snapshot.artifact_id.clone(),
        base_revision: snapshot.revision,
        origin: TransactionOrigin::System,
        commands: commands
            .into_iter()
            .enumerate()
            .map(|(i, cmd)| CommandRecord {
                command_id: format!("collection-{i}"),
                type_id: cmd.type_id().into(),
                payload: json!(cmd),
            })
            .collect(),
    };
    envelope
        .validate()
        .map_err(|e| AppError::BadRequest(e.to_string()))?;
    let _ = spreadsheet_support::execute(
        state,
        user,
        snapshot,
        envelope,
        Default::default(),
        Some(update),
        None,
    )
    .await?;
    Ok(())
}
#[derive(Deserialize)]
#[serde(tag = "type", rename_all = "camelCase", deny_unknown_fields)]
pub enum Configure {
    Save {
        version: i64,
        form: Box<Form>,
        access: Access,
    },
    Attach {
        id: String,
        version: i64,
        count: i64,
    },
}
pub async fn configure(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(id): Path<String>,
    headers: HeaderMap,
    Json(input): Json<Configure>,
) -> Result<Json<Value>, AppError> {
    let _guard = state.write_lock.lock().await;
    owner(&state, &user, &id).await?;
    let tx = transaction(&headers)?;
    if let Some(record) = db::get_artifact_transaction(&state.pool, &id, &tx).await? {
        if record.author_id != user.id || record.client_actor_id != "collection" {
            return Err(AppError::VersionConflict);
        }
        return management(&state, &user, &id).await;
    }
    let (_, snap) = load_canonical_artifact(&state, &user, &id).await?;
    if request_context::if_match(&headers)? != snap.revision {
        return Err(AppError::VersionConflict);
    }
    let model = grid(&snap)?;
    let current = bound(&state, &id).await?;
    let mut commands = Vec::new();
    let sheet = current
        .as_ref()
        .map(|l| l.sheet_id.clone())
        .unwrap_or_else(|| format!("form-{}", Uuid::new_v4()));
    if current.is_none() {
        let mut name = "收集结果".to_owned();
        for i in 2.. {
            if !model.sheets.iter().any(|s| s.name == name) {
                break;
            }
            name = format!("收集结果 {i}");
        }
        commands.push(SpreadsheetCommand::CreateSheet {
            id: sheet.clone(),
            name,
        });
    }
    let (form_id, version, form, access) = match input {
        Configure::Save {
            version,
            form,
            access,
        } => {
            form.validate().map_err(AppError::BadRequest)?;
            access.check_reminder()?;
            if version != current.as_ref().map_or(0, |l| l.version) {
                return Err(AppError::VersionConflict);
            }
            if access.allowed.len() > 1000
                || access
                    .allowed
                    .iter()
                    .any(|s| s.trim().is_empty() || s.trim() != s || s.len() > 128)
            {
                return Err(AppError::BadRequest("请检查填写人员名单".into()));
            }
            let form_id = if let Some(l) = current {
                let prior = collection::read(l.sheet(model)?).map_err(AppError::Internal)?;
                if prior.questions != form.questions {
                    if l.count(&state, None).await? > 0 {
                        return Err(AppError::BadRequest("已收到答卷，不能更改题目".into()));
                    }
                    if crate::spreadsheet_protection::read(&state, &id)
                        .await?
                        .has_preview_rules(&sheet)
                    {
                        return Err(AppError::BadRequest(
                            "请先移除收集结果表的脱敏显示规则，再更改题目".into(),
                        ));
                    }
                    for col in form.questions.len()..prior.questions.len() {
                        commands.push(SpreadsheetCommand::ClearCell {
                            sheet_id: sheet.clone(),
                            row: 0,
                            column: col as u32 + 2,
                        });
                    }
                }
                l.id
            } else {
                Uuid::new_v4().to_string()
            };
            (form_id, version, *form, json!(access).to_string())
        }
        Configure::Attach {
            id: form_id,
            version,
            count,
        } => {
            if current.is_some() {
                return Err(AppError::VersionConflict);
            }
            let l = by_id(&state, &form_id).await?;
            owner(&state, &user, &l.artifact_id).await?;
            if l.version != version || l.count(&state, None).await? != count {
                return Err(AppError::VersionConflict);
            }
            if crate::spreadsheet_protection::read(&state, &l.artifact_id)
                .await?
                .private_range(&l.sheet_id, oo_schema::GridRange::default())
            {
                return Err(AppError::BadRequest(
                    "收集结果已按行保护，无法将答卷转入其他工作簿".into(),
                ));
            }
            let source = head(&state, &l.artifact_id).await?;
            let prior = l.sheet(grid(&source)?)?;
            let form = collection::read(prior).map_err(AppError::Internal)?;
            for c in prior.cells.iter().filter(|c| c.row > 0) {
                commands.push(SpreadsheetCommand::SetCell {
                    sheet_id: sheet.clone(),
                    row: c.row,
                    column: c.column,
                    value: c.value.clone(),
                    formula: None,
                    attrs: c.attrs.clone(),
                });
            }
            (form_id, version, form, l.access_json)
        }
    };
    commands.extend(
        form.headers(&sheet, version + 1)
            .map_err(AppError::BadRequest)?,
    );
    commit(
        &state,
        &user,
        snap,
        tx,
        commands,
        Update::Configure {
            form_id,
            sheet,
            version,
            access,
        },
    )
    .await?;
    management(&state, &user, &id).await
}

fn allowed(link: &Link, user: &CurrentUser) -> Result<Access, AppError> {
    let access = link.access()?;
    if !access.allowed.is_empty() && !access.allowed.contains(&user.id) {
        return Err(AppError::Forbidden);
    }
    Ok(access)
}
fn open(access: &Access) -> bool {
    access.published && access.deadline.is_none_or(|d| d > Utc::now())
}
pub async fn view(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(form_id): Path<String>,
) -> Result<Json<Value>, AppError> {
    let _guard = state.write_lock.lock().await;
    let link = by_id(&state, &form_id).await?;
    let access = allowed(&link, &user)?;
    if !open(&access) {
        return Ok(Json(json!({"status":"closed"})));
    }
    let snap = head(&state, &link.artifact_id).await?;
    let form = collection::read(link.sheet(grid(&snap)?)?).map_err(AppError::Internal)?;
    let mine: Vec<(String, i64)> = if access.allow_edit {
        sqlx::query_as("SELECT response_id,row_no FROM collection_receipts WHERE form_id=? AND user_id=? ORDER BY row_no DESC")
            .bind(&form_id).bind(&user.id).fetch_all(&state.pool).await?
    } else {
        Vec::new()
    };
    let add_mine = |mut body: Value| {
        if access.allow_edit {
            let timestamps: std::collections::HashMap<_, _> = link
                .sheet(grid(&snap)?)?
                .cells
                .iter()
                .filter(|c| c.column == 0)
                .map(|c| (i64::from(c.row), c.value.as_ref()))
                .collect();
            body["mine"] = Value::Array(
                mine.iter()
                    .map(|(id, row)| json!({"id":id,"updatedAt":timestamps.get(row)}))
                    .collect(),
            );
        }
        Ok::<_, AppError>(Json(body))
    };
    if access.once && link.count(&state, Some(&user.id)).await? > 0 {
        let mut result = json!({"status":"submitted","closing":form.closing});
        if let Some(image) = form.closing_image {
            result["closingImage"] = json!(image);
        }
        if let Some(link) = form.closing_link {
            result["closingLink"] = json!(link);
        }
        return add_mine(result);
    }
    add_mine(json!({"status":"open","version":link.version,"form":form,"deadline":access.deadline}))
}
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Answers {
    answers: Vec<Vec<String>>,
}
pub async fn answer(
    State(state): State<AppState>,
    user: CurrentUser,
    Path(form_id): Path<String>,
    headers: HeaderMap,
    Json(body): Json<Answers>,
) -> Result<StatusCode, AppError> {
    let _guard = state.write_lock.lock().await;
    let link = by_id(&state, &form_id).await?;
    let access = allowed(&link, &user)?;
    let tx = transaction(&headers)?;
    let prior: Option<String> = sqlx::query_scalar(
        "SELECT user_id FROM collection_receipts WHERE form_id=? AND transaction_id=?",
    )
    .bind(&form_id)
    .bind(&tx)
    .fetch_optional(&state.pool)
    .await?;
    if let Some(who) = prior {
        return if who == user.id {
            Ok(StatusCode::NO_CONTENT)
        } else {
            Err(AppError::VersionConflict)
        };
    }
    if !open(&access) {
        return Err(AppError::Forbidden);
    }
    if edit_replay(&state, &form_id, &tx).await?.is_some() {
        return Err(AppError::VersionConflict);
    }
    if request_context::if_match(&headers)? != link.version as u64
        || (access.once && link.count(&state, Some(&user.id)).await? > 0)
        || db::get_artifact_transaction(&state.pool, &link.artifact_id, &tx)
            .await?
            .is_some()
    {
        return Err(AppError::VersionConflict);
    }
    let snap = head(&state, &link.artifact_id).await?;
    let sheet = link.sheet(grid(&snap)?)?;
    let form = collection::read(sheet).map_err(AppError::Internal)?;
    let row = sheet.cells.iter().map(|c| c.row).max().unwrap_or(0) + 1;
    let commands = form
        .answer(
            &sheet.id,
            row,
            &user.id,
            &Utc::now().to_rfc3339(),
            &body.answers,
        )
        .map_err(AppError::BadRequest)?;
    commit(
        &state,
        &user,
        snap,
        tx,
        commands,
        Update::Answer {
            form_id,
            version: link.version,
            row,
            edit: None,
            notify: access.notify_owner,
        },
    )
    .await?;
    Ok(StatusCode::NO_CONTENT)
}

pub async fn reminders_worker(state: AppState) {
    let mut interval = tokio::time::interval(std::time::Duration::from_secs(30));
    interval.set_missed_tick_behavior(tokio::time::MissedTickBehavior::Skip);
    loop {
        interval.tick().await;
        if let Err(error) = crate::smart_automation::flush_due(&state).await {
            tracing::warn!(?error, "智能表提醒投递失败，下次轮询重试");
        }
        if let Err(error) = flush_due(&state).await {
            tracing::warn!(?error, "收集表提醒投递失败，下次轮询重试");
        }
    }
}

pub(crate) async fn reminder_title(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
) -> Result<Option<String>, AppError> {
    let _guard = state.write_lock.lock().await;
    let link = match by_id(state, id).await {
        Ok(l) => l,
        Err(AppError::NotFound(_)) => return Ok(None),
        Err(e) => return Err(e),
    };
    let access = link.access()?;
    if !open(&access)
        || access.reminder.is_none()
        || !access.allowed.contains(&user.id)
        || link.count(state, Some(&user.id)).await? > 0
    {
        return Ok(None);
    }
    let snap = head(state, &link.artifact_id).await?;
    let form = collection::read(link.sheet(grid(&snap)?)?).map_err(AppError::Internal)?;
    Ok(Some(form.title))
}

async fn edit_replay(state: &AppState, id: &str, tx: &str) -> Result<Option<String>, AppError> {
    Ok(sqlx::query_scalar(
        "SELECT response_id FROM collection_edits WHERE form_id=? AND transaction_id=?",
    )
    .bind(id)
    .bind(tx)
    .fetch_optional(&state.pool)
    .await?)
}
async fn owned_row(
    state: &AppState,
    user: &CurrentUser,
    id: &str,
    response: &str,
) -> Result<(Link, Access, u32, i64), AppError> {
    let link = by_id(state, id).await?;
    let access = allowed(&link, user)?;
    if !open(&access) || !access.allow_edit {
        return Err(AppError::Forbidden);
    }
    let (row,revision):(u32,i64)=sqlx::query_as("SELECT row_no,revision FROM collection_receipts WHERE form_id=? AND response_id=? AND user_id=?")
        .bind(id).bind(response).bind(&user.id).fetch_optional(&state.pool).await?.ok_or(AppError::Forbidden)?;
    Ok((link, access, row, revision))
}

pub async fn read_response(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, response)): Path<(String, String)>,
) -> Result<Json<Value>, AppError> {
    let _guard = state.write_lock.lock().await;
    let (link, access, row, revision) = owned_row(&state, &user, &id, &response).await?;
    let snap = head(&state, &link.artifact_id).await?;
    let sheet = link.sheet(grid(&snap)?)?;
    let form = collection::read(sheet).map_err(AppError::Internal)?;
    let answers = form
        .answers_for(sheet, row, &user.id)
        .map_err(|_| AppError::Forbidden)?;
    Ok(Json(
        json!({"status":"open","form":form,"version":link.version,"deadline":access.deadline,"revision":revision,"answers":answers}),
    ))
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Revision {
    answers: Vec<Vec<String>>,
    revision: i64,
}

pub async fn revise(
    State(state): State<AppState>,
    user: CurrentUser,
    Path((id, response)): Path<(String, String)>,
    headers: HeaderMap,
    Json(input): Json<Revision>,
) -> Result<StatusCode, AppError> {
    let _guard = state.write_lock.lock().await;
    let (link, access, row, current) = owned_row(&state, &user, &id, &response).await?;
    let tx = transaction(&headers)?;
    if let Some(previous) = edit_replay(&state, &id, &tx).await? {
        return if previous == response {
            Ok(StatusCode::NO_CONTENT)
        } else {
            Err(AppError::VersionConflict)
        };
    }
    let duplicate: bool = sqlx::query_scalar(
        "SELECT EXISTS(SELECT 1 FROM collection_receipts WHERE form_id=? AND transaction_id=?)",
    )
    .bind(&id)
    .bind(&tx)
    .fetch_one(&state.pool)
    .await?;
    if duplicate
        || current != input.revision
        || request_context::if_match(&headers)? != link.version as u64
        || db::get_artifact_transaction(&state.pool, &link.artifact_id, &tx)
            .await?
            .is_some()
    {
        return Err(AppError::VersionConflict);
    }
    let snap = head(&state, &link.artifact_id).await?;
    let sheet = link.sheet(grid(&snap)?)?;
    let form = collection::read(sheet).map_err(AppError::Internal)?;
    let commands = form
        .revise_answer(
            sheet,
            row,
            &user.id,
            &Utc::now().to_rfc3339(),
            &input.answers,
        )
        .map_err(AppError::BadRequest)?;
    commit(
        &state,
        &user,
        snap,
        tx,
        commands,
        Update::Answer {
            form_id: id,
            version: link.version,
            row,
            edit: Some((response, current)),
            notify: access.notify_owner,
        },
    )
    .await?;
    Ok(StatusCode::NO_CONTENT)
}
