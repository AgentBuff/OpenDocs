use sqlx::{Connection, SqliteConnection};

#[tokio::test]
async fn legacy_receipts_follow_submission_order_per_form_and_keep_inbox_history(
) -> sqlx::Result<()> {
    let mut db = SqliteConnection::connect("sqlite::memory:").await?;
    let migrations = sqlx::migrate!("./migrations");
    for step in migrations.iter().filter(|m| m.version <= 31) {
        sqlx::raw_sql(step.sql.clone()).execute(&mut db).await?;
    }
    // A single author can submit several times. Neither transaction IDs nor
    // author IDs determine which physical row can be edited after upgrading.
    sqlx::raw_sql(
        "INSERT INTO artifacts(id,kind,title,owner_id,size,source_key,snapshot_key,created_at,updated_at)
         VALUES ('a','spreadsheet','A','owner',1,'a','a','t','t'),
                ('b','spreadsheet','B','owner',1,'b','b','t','t');
         INSERT INTO spreadsheet_collections VALUES ('one','a','s',1,'{}'), ('two','b','s',1,'{}');
         INSERT INTO collection_receipts VALUES ('one','z','lee'), ('two','a','lee'),
                                                ('one','a','jo'), ('one','m','lee');
         INSERT INTO artifact_notifications(id,recipient,artifact_id,event,created_at,seen,grant_actor)
         VALUES (42,'lee','a','share','t',1,'owner'), (99,'jo','b','share','t',0,'owner');
         DELETE FROM artifact_notifications WHERE id=99;",
    ).execute(&mut db).await?;
    let mut tx = db.begin().await?;
    sqlx::raw_sql(include_str!("../migrations/0032_collection_responses.sql"))
        .execute(&mut *tx)
        .await?;
    tx.commit().await?;

    let receipts: Vec<(String, String, i64)> = sqlx::query_as(
        "SELECT form_id,transaction_id,row_no FROM collection_receipts
         WHERE revision=1 AND length(response_id)=32 ORDER BY form_id,row_no",
    )
    .fetch_all(&mut db)
    .await?;
    assert_eq!(
        receipts,
        [
            ("one".into(), "z".into(), 1),
            ("one".into(), "a".into(), 2),
            ("one".into(), "m".into(), 3),
            ("two".into(), "a".into(), 1),
        ]
    );
    let history: (i64, bool, String) = sqlx::query_as(
        "SELECT id,seen,grant_actor FROM artifact_notifications WHERE recipient='lee'",
    )
    .fetch_one(&mut db)
    .await?;
    assert_eq!(history, (42, true, "owner".into()));
    let next = sqlx::query(
        "INSERT INTO artifact_notifications(recipient,artifact_id,event,created_at,form_id)
         VALUES ('jo','a','collectionReminder','t','one')",
    )
    .execute(&mut db)
    .await?;
    assert_eq!(next.last_insert_rowid(), 100);
    assert!(sqlx::query("PRAGMA foreign_key_check")
        .fetch_optional(&mut db)
        .await?
        .is_none());
    Ok(())
}
