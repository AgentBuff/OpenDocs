//! Optional, separately encrypted, short-lived Studio cache. It must not be
//! included in Office backup/restore or reused between data directories.
use super::*;
use sqlx::{sqlite::SqliteConnectOptions, SqlitePool};
use std::path::Path as FsPath;

#[derive(Clone)]
pub(crate) struct Shared(Arc<SqlitePool>);

fn invalid() -> AppError {
    AppError::Internal("Studio 临时记录无效，请重新发送选区".into())
}

pub(super) fn encode<T: Serialize>(item: &T) -> Result<Vec<u8>, AppError> {
    serde_json::to_vec(item).map_err(|_| invalid())
}
pub(super) fn decode<T: serde::de::DeserializeOwned>(bytes: &[u8]) -> Result<T, AppError> {
    serde_json::from_slice(bytes).map_err(|_| invalid())
}

impl Shared {
    pub(crate) async fn open(
        data: &FsPath,
        dir: &FsPath,
        auth: &crate::auth::OidcPublicConfig,
    ) -> Result<Self, Box<dyn std::error::Error>> {
        if !crate::storage_cipher::enabled() {
            return Err("跨进程 Studio 审阅需要启用加密存储".into());
        }
        let data = data.canonicalize()?;
        let dir = dir.canonicalize()?;
        if !dir.is_dir() || dir.starts_with(&data) {
            return Err("OO_STUDIO_CACHE_DIR 必须是数据目录外的独立目录".into());
        }
        #[cfg(unix)]
        {
            use std::os::unix::fs::PermissionsExt;
            if dir.metadata()?.permissions().mode() & 0o077 != 0 {
                return Err("Studio 缓存目录仅限服务账号访问，请使用权限 0700".into());
            }
        }
        let tag = crate::store::checksum(data.as_os_str().as_encoded_bytes());
        let path = dir.join(format!("studio-v1-{tag}.db"));
        if path.symlink_metadata().is_ok_and(|m| !m.is_file()) {
            return Err("Studio 缓存必须是普通文件".into());
        }
        // Use the exact SQLCipher setup and engine verification of the main
        // pool, without running Office migrations or enabling persistent WAL.
        let options = SqliteConnectOptions::new()
            .filename(path)
            .journal_mode(sqlx::sqlite::SqliteJournalMode::Delete)
            .pragma("secure_delete", "ON");
        let db = crate::db::open_pool(options).await?;
        let shared = Self::init(db.clone(), &auth.issuer, &auth.client_id).await;
        if shared.is_err() {
            db.close().await;
        }
        shared
    }

    pub(crate) fn pool(&self) -> SqlitePool {
        self.0.as_ref().clone()
    }

    async fn init(
        db: SqlitePool,
        issuer: &str,
        client: &str,
    ) -> Result<Self, Box<dyn std::error::Error>> {
        // Equal tenant IDs and subjects from different identity providers
        // must never be allowed to exchange a selection or claim a review.
        sqlx::query(
            "CREATE TABLE IF NOT EXISTS provider(
            id INTEGER PRIMARY KEY CHECK(id=1), issuer TEXT NOT NULL, client TEXT NOT NULL)",
        )
        .execute(&db)
        .await?;
        sqlx::query("INSERT OR IGNORE INTO provider VALUES(1,?,?)")
            .bind(issuer)
            .bind(client)
            .execute(&db)
            .await?;
        let same: bool =
            sqlx::query_scalar("SELECT issuer=? AND client=? FROM provider WHERE id=1")
                .bind(issuer)
                .bind(client)
                .fetch_one(&db)
                .await?;
        if !same {
            return Err("Studio 缓存的身份提供方或客户端已变化，请使用新的独立缓存目录".into());
        }
        sqlx::query(
            "CREATE TABLE IF NOT EXISTS slots(
            bucket TEXT NOT NULL, id TEXT NOT NULL, tenant TEXT NOT NULL,
            principal TEXT NOT NULL, artifact TEXT NOT NULL, expires INTEGER NOT NULL,
            phase TEXT NOT NULL, payload BLOB NOT NULL, PRIMARY KEY(bucket,id))",
        )
        .execute(&db)
        .await?;
        sqlx::query("CREATE INDEX IF NOT EXISTS review_list ON slots(bucket,phase,artifact,tenant,principal,expires)")
            .execute(&db).await?;
        Self::purge(&db).await?;
        let db = Arc::new(db);
        let weak = Arc::downgrade(&db);
        tokio::spawn(async move {
            loop {
                tokio::time::sleep(Duration::from_secs(30)).await;
                let Some(pool) = weak.upgrade() else { break };
                if pool.is_closed() {
                    break;
                }
                if Self::purge(&pool).await.is_err() {
                    tracing::warn!("Studio 临时记录清理失败，将再次尝试");
                }
            }
        });
        Ok(Self(db))
    }
    async fn purge(pool: &SqlitePool) -> Result<(), sqlx::Error> {
        sqlx::query("DELETE FROM slots WHERE expires<=?")
            .bind(now())
            .execute(pool)
            .await?;
        Ok(())
    }
    pub(super) async fn forget(&self, id: &str) -> Result<(), AppError> {
        sqlx::query("DELETE FROM slots WHERE artifact=?")
            .bind(id)
            .execute(self.0.as_ref())
            .await?;
        Ok(())
    }
    // A single SQL statement enforces both caps across processes. Selection
    // tickets and proposals have separate budgets, as in memory-only mode.
    pub(super) async fn insert(&self, id: &str, item: &impl Slot) -> Result<bool, AppError> {
        let (bucket, tenant, user, artifact, deadline) = item.identity();
        let ts = now();
        let result = sqlx::query(
            "INSERT INTO slots(bucket,id,tenant,principal,artifact,expires,phase,payload)
            SELECT ?,?,?,?,?,?,'waiting',?
            WHERE (SELECT count(*) FROM slots WHERE bucket=? AND expires>?) < ?
              AND (SELECT count(*) FROM slots WHERE bucket=? AND expires>?
                    AND tenant=? AND principal=? AND phase!='done') < ?",
        )
        .bind(bucket)
        .bind(id)
        .bind(tenant)
        .bind(user)
        .bind(artifact)
        .bind(deadline)
        .bind(encode(item)?)
        .bind(bucket)
        .bind(ts)
        .bind(MAX_PENDING as i64)
        .bind(bucket)
        .bind(ts)
        .bind(tenant)
        .bind(user)
        .bind(MAX_PER_USER as i64)
        .execute(self.0.as_ref())
        .await?;
        Ok(result.rows_affected() == 1)
    }
    pub(super) async fn take(
        &self,
        key: &str,
        tenant: &str,
        user: &str,
    ) -> Result<Pending, AppError> {
        let row: Vec<u8> = sqlx::query_scalar(
            "DELETE FROM slots WHERE bucket='ticket'
             AND id=? AND tenant=? AND principal=? AND expires>? RETURNING payload",
        )
        .bind(key)
        .bind(tenant)
        .bind(user)
        .bind(now())
        .fetch_optional(self.0.as_ref())
        .await?
        .ok_or(AppError::Forbidden)?;
        decode(&row)
    }
    pub(super) async fn get(&self, key: &str, user: &CurrentUser) -> Result<Vec<u8>, AppError> {
        sqlx::query_scalar(
            "SELECT payload FROM slots WHERE bucket='review'
             AND id=? AND tenant=? AND principal=? AND expires>?",
        )
        .bind(key)
        .bind(&user.tenant_id)
        .bind(&user.id)
        .bind(now())
        .fetch_optional(self.0.as_ref())
        .await?
        .ok_or(AppError::Forbidden)
    }
    pub(super) async fn set(
        &self,
        key: &str,
        item: &impl Slot,
        phase: &str,
    ) -> Result<(), AppError> {
        let (_, tenant, user, artifact, _) = item.identity();
        let result = sqlx::query(
            "UPDATE slots SET phase=?,payload=? WHERE bucket='review'
             AND id=? AND tenant=? AND principal=? AND artifact=? AND expires>?",
        )
        .bind(phase)
        .bind(encode(item)?)
        .bind(key)
        .bind(tenant)
        .bind(user)
        .bind(artifact)
        .bind(now())
        .execute(self.0.as_ref())
        .await?;
        if result.rows_affected() != 1 {
            return Err(AppError::Forbidden);
        }
        Ok(())
    }
    pub(super) async fn has_pending(&self, id: &str, user: &CurrentUser) -> Result<bool, AppError> {
        Ok(sqlx::query_scalar(
            "SELECT EXISTS(SELECT 1 FROM slots WHERE bucket='review' AND phase='pending'
             AND artifact=? AND tenant=? AND principal=? AND expires>?)",
        )
        .bind(id)
        .bind(&user.tenant_id)
        .bind(&user.id)
        .bind(now())
        .fetch_one(self.0.as_ref())
        .await?)
    }
    pub(super) async fn pending(
        &self,
        id: &str,
        user: &CurrentUser,
    ) -> Result<Vec<(String, Vec<u8>)>, AppError> {
        Ok(sqlx::query_as(
            "SELECT id,payload FROM slots WHERE bucket='review' AND phase='pending'
             AND artifact=? AND tenant=? AND principal=? AND expires>? ORDER BY rowid",
        )
        .bind(id)
        .bind(&user.tenant_id)
        .bind(&user.id)
        .bind(now())
        .fetch_all(self.0.as_ref())
        .await?)
    }
}

pub(super) trait Slot: Serialize {
    fn identity(&self) -> (&str, &str, &str, &str, i64);
}

impl Slot for Pending {
    fn identity(&self) -> (&str, &str, &str, &str, i64) {
        (
            "ticket",
            &self.tenant,
            &self.user,
            &self.artifact,
            self.expires.until,
        )
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::agent_context::tests::pending;
    use sqlx::sqlite::SqlitePoolOptions;

    async fn pool() -> SqlitePool {
        SqlitePoolOptions::new()
            .max_connections(1)
            .connect("sqlite::memory:")
            .await
            .unwrap()
    }

    #[tokio::test]
    async fn cannot_switch_identity_provider_in_an_existing_cache() {
        let db = pool().await;
        let cache = Shared::init(db.clone(), "issuer", "office").await.unwrap();
        assert!(Shared::init(db.clone(), "other", "office").await.is_err());
        assert!(Shared::init(db.clone(), "issuer", "another-client")
            .await
            .is_err());
        let _second = Shared::init(db, "issuer", "office").await.unwrap();
        drop(cache);
    }

    #[tokio::test]
    async fn expired_slots_are_unreadable_before_cleanup_and_do_not_count_towards_quota() {
        let db = pool().await;
        let cache = Shared::init(db.clone(), "issuer", "office").await.unwrap();
        let inbox = Inbox::new(Some(cache.clone()));
        let ticket = inbox.insert(pending(Deadline::new(TTL))).await.unwrap();
        let id = Uuid::parse_str(&ticket.reference).unwrap();
        let stored: String = sqlx::query_scalar("SELECT id FROM slots")
            .fetch_one(&db)
            .await
            .unwrap();
        assert_eq!(stored, crate::store::checksum(id.as_bytes()));
        sqlx::query("UPDATE slots SET expires=0")
            .execute(&db)
            .await
            .unwrap();
        assert!(inbox.take(id, "org", "alice").await.is_err());
        for _ in 0..MAX_PER_USER {
            inbox.insert(pending(Deadline::new(TTL))).await.unwrap();
        }
        assert!(inbox.insert(pending(Deadline::new(TTL))).await.is_err());
        Shared::purge(&db).await.unwrap();
        let count: i64 = sqlx::query_scalar("SELECT count(*) FROM slots")
            .fetch_one(&db)
            .await
            .unwrap();
        assert_eq!(count, MAX_PER_USER as i64);
        cache.forget("book").await.unwrap();
        inbox.insert(pending(Deadline::new(TTL))).await.unwrap();
    }
}
