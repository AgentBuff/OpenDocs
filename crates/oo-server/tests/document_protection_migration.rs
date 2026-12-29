#[tokio::test]
async fn extending_review_modes_preserves_password_checks_and_versions() {
    let pool = sqlx::SqlitePool::connect("sqlite::memory:").await.unwrap();
    sqlx::raw_sql("CREATE TABLE artifacts(id TEXT PRIMARY KEY); INSERT INTO artifacts VALUES ('doc'),('free');")
        .execute(&pool).await.unwrap();
    sqlx::raw_sql(include_str!("../migrations/0020_document_protection.sql"))
        .execute(&pool)
        .await
        .unwrap();
    sqlx::raw_sql("INSERT INTO document_protection VALUES('doc',7,'controlsOnly','verifier'),('free',3,'off',NULL);")
        .execute(&pool).await.unwrap();
    sqlx::raw_sql(include_str!("../migrations/0035_document_review_modes.sql"))
        .execute(&pool)
        .await
        .unwrap();
    let rows: Vec<(String, i64, String, Option<String>)> =
        sqlx::query_as("SELECT * FROM document_protection ORDER BY artifact_id")
            .fetch_all(&pool)
            .await
            .unwrap();
    assert_eq!(
        rows,
        vec![
            (
                "doc".into(),
                7,
                "controlsOnly".into(),
                Some("verifier".into())
            ),
            ("free".into(), 3, "off".into(), None)
        ]
    );
    for mode in ["suggestionsOnly", "commentsOnly"] {
        assert!(
            sqlx::query("UPDATE document_protection SET mode=? WHERE artifact_id='free'")
                .bind(mode)
                .execute(&pool)
                .await
                .is_err()
        );
        sqlx::query("UPDATE document_protection SET mode=? WHERE artifact_id='doc'")
            .bind(mode)
            .execute(&pool)
            .await
            .unwrap();
    }
    sqlx::query("DELETE FROM artifacts WHERE id='doc'")
        .execute(&pool)
        .await
        .unwrap();
    assert_eq!(
        sqlx::query_scalar::<_, i64>("SELECT count(*) FROM document_protection")
            .fetch_one(&pool)
            .await
            .unwrap(),
        1
    );
}
