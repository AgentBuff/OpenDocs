//! Offline only. SQLCipher writes directly into a fresh encrypted database.
//! The source is an immutable, checkpointed SQLite image. No key enters SQL logs.
use crate::{
    db, storage_cipher,
    store::{self, BlobStore, LocalFsStore},
};
use sqlx::{
    sqlite::{SqliteConnectOptions, SqlitePoolOptions},
    AssertSqlSafe, ConnectOptions, SqliteConnection,
};
use std::{
    collections::{BTreeMap, HashMap},
    env, fs,
    path::{Path, PathBuf},
    time::SystemTime,
};

const DATABASE: &str = "open-office.db";
type Result<T> = std::result::Result<T, Box<dyn std::error::Error>>;
type Index = BTreeMap<PathBuf, (u64, SystemTime)>;

pub struct Report {
    pub tables: usize,
    pub artifacts: i64,
    pub snapshots: i64,
    pub blobs: usize,
    pub backups: usize,
}

// Remove only our own unpublished directory on ordinary errors. An interrupted
// process may leave a private staging directory, never an active installation.
struct Stage(PathBuf);
impl Drop for Stage {
    fn drop(&mut self) {
        if !self.0.as_os_str().is_empty() {
            let _ = fs::remove_dir_all(&self.0);
        }
    }
}

fn inventory(root: &Path) -> Result<Index> {
    let mut found = BTreeMap::new();
    let mut pending = vec![PathBuf::new()];
    while let Some(relative) = pending.pop() {
        for item in fs::read_dir(root.join(&relative))? {
            let item = item?;
            let name = item.file_name();
            let name = name.to_str().ok_or("源目录含非 UTF-8 文件名")?;
            let path = relative.join(name);
            let meta = fs::symlink_metadata(item.path())?;
            if meta.is_symlink() || !(meta.is_dir() || meta.is_file()) {
                return Err("源目录不能包含链接或特殊文件".into());
            }
            if relative.as_os_str().is_empty() {
                match name {
                    "blobs" | "schema-backup" if meta.is_dir() => pending.push(path.clone()),
                    DATABASE if meta.is_file() => {}
                    "open-office.db-wal" | "open-office.db-journal" | "open-office.db-shm" => {
                        return Err("发现 SQLite 伴随文件。请先正常停服，在完整离线副本中完成恢复和检查点，勿手动删除日志。".into());
                    }
                    crate::write_lock::FILE_NAME if meta.is_file() && meta.len() == 0 => continue,
                    ".DS_Store" if meta.is_file() => continue,
                    _ => return Err("源目录含非标准项目，请使用仅含数据库、blobs 和可选 schema-backup 的离线副本".into()),
                }
            } else {
                if name == ".oo-key-check" {
                    return Err("对象目录已加密，不能重复转换".into());
                }
                if meta.is_dir() {
                    pending.push(path.clone());
                }
            }
            found.insert(path, (meta.len(), meta.modified()?));
        }
    }
    if !found.contains_key(Path::new(DATABASE)) || !found.contains_key(Path::new("blobs")) {
        return Err("源目录必须包含 open-office.db 和 blobs".into());
    }
    Ok(found)
}

fn immutable_uri(path: &Path) -> Result<String> {
    let mut uri = url::Url::from_file_path(path).map_err(|_| "数据库路径不可用")?;
    uri.set_query(Some("mode=ro&immutable=1"));
    Ok(uri.to_string())
}

fn options(path: &Path) -> Result<SqliteConnectOptions> {
    let key = storage_cipher::database_key()?.ok_or("需要 OO_STORAGE_KEY_FILE")?;
    Ok(SqliteConnectOptions::new()
        .filename(path)
        .disable_statement_logging()
        .pragma("key", key)
        .pragma("temp_store", "MEMORY"))
}

async fn attach(conn: &mut SqliteConnection, source: &Path) -> Result<()> {
    let version: Option<String> = sqlx::query_scalar("PRAGMA cipher_version")
        .fetch_optional(&mut *conn)
        .await?;
    if version.unwrap_or_default().is_empty() {
        return Err("SQLCipher 不可用".into());
    }
    sqlx::query("ATTACH DATABASE ? AS plain KEY ''")
        .bind(immutable_uri(&source.join(DATABASE))?)
        .execute(&mut *conn)
        .await?;
    Ok(())
}

async fn export(source: &Path, target: &Path) -> Result<()> {
    use std::io::Read;
    let db = target.join(DATABASE);
    let mut conn = options(&db)?
        .create_if_missing(true)
        .foreign_keys(false)
        .connect()
        .await?;
    attach(&mut conn, source).await?;
    let integrity: String = sqlx::query_scalar("PRAGMA plain.integrity_check")
        .fetch_one(&mut conn)
        .await?;
    if integrity != "ok" {
        return Err("源数据库完整性检查失败".into());
    }
    let applied: Vec<(i64, bool, Vec<u8>)> = sqlx::query_as(
        "SELECT version, success, checksum FROM plain._sqlx_migrations ORDER BY version",
    )
    .fetch_all(&mut conn)
    .await?;
    let migrations = sqlx::migrate!("./migrations");
    if !applied
        .iter()
        .map(|(v, ok, sum)| (*v, *ok, sum.as_slice()))
        .eq(migrations
            .iter()
            .map(|m| (m.version, true, m.checksum.as_ref())))
    {
        return Err("源库迁移记录与当前 Office 版本不一致，请先在离线副本中按版本说明升级".into());
    }
    let vacuum: i64 = sqlx::query_scalar("PRAGMA plain.auto_vacuum")
        .fetch_one(&mut conn)
        .await?;
    sqlx::query(AssertSqlSafe(format!("PRAGMA main.auto_vacuum = {vacuum}")))
        .execute(&mut conn)
        .await?;
    sqlx::query("SELECT sqlcipher_export('main', 'plain')")
        .execute(&mut conn)
        .await?;
    for field in ["user_version", "application_id"] {
        let value: i64 = sqlx::query_scalar(AssertSqlSafe(format!("PRAGMA plain.{field}")))
            .fetch_one(&mut conn)
            .await?;
        sqlx::query(AssertSqlSafe(format!("PRAGMA main.{field} = {value}")))
            .execute(&mut conn)
            .await?;
    }
    sqlx::Connection::close(conn).await?;
    let mut header = [0u8; 16];
    fs::File::open(db)?.read_exact(&mut header)?;
    if &header == b"SQLite format 3\0" {
        return Err("目标数据库未加密".into());
    }
    Ok(())
}

async fn verify(conn: &mut SqliteConnection, source: &Path) -> Result<usize> {
    attach(conn, source).await?;
    let result: String = sqlx::query_scalar("PRAGMA main.integrity_check")
        .fetch_one(&mut *conn)
        .await?;
    if result != "ok"
        || sqlx::query("PRAGMA main.foreign_key_check")
            .fetch_optional(&mut *conn)
            .await?
            .is_some()
    {
        return Err("目标数据库完整性或外键检查失败".into());
    }
    let objects = |schema: &str| {
        AssertSqlSafe(format!(
        "SELECT type,name,tbl_name FROM {schema}.sqlite_schema WHERE name NOT GLOB 'sqlite_*' OR name='sqlite_sequence' ORDER BY type,name"))
    };
    let before: Vec<(String, String, String)> = sqlx::query_as(objects("plain"))
        .fetch_all(&mut *conn)
        .await?;
    let after: Vec<(String, String, String)> = sqlx::query_as(objects("main"))
        .fetch_all(&mut *conn)
        .await?;
    if before != after {
        return Err("表、索引或触发器与源库不一致".into());
    }
    let mut count = 0;
    for (_, name, _) in before.iter().filter(|(kind, _, _)| kind == "table") {
        let table = format!("\"{}\"", name.replace('"', "\"\""));
        let same: bool = sqlx::query_scalar(AssertSqlSafe(format!(
            "SELECT (SELECT COUNT(*) FROM plain.{table}) = (SELECT COUNT(*) FROM main.{table})
             AND NOT EXISTS(SELECT * FROM plain.{table} EXCEPT SELECT * FROM main.{table})
             AND NOT EXISTS(SELECT * FROM main.{table} EXCEPT SELECT * FROM plain.{table})"
        )))
        .fetch_one(&mut *conn)
        .await?;
        if !same {
            return Err("目标表与源表记录不一致".into());
        }
        count += 1;
    }
    sqlx::query("DETACH DATABASE plain")
        .execute(&mut *conn)
        .await?;
    Ok(count)
}

type Digests = HashMap<String, (String, i64)>;

async fn copy_tree(
    root: &str,
    index: &Index,
    source: &Path,
    target: &Path,
    expected: &Digests,
) -> Result<usize> {
    if !index.contains_key(Path::new(root)) {
        return Ok(0);
    }
    let out = LocalFsStore::new(target.join(root)).await?;
    let mut copied = 0;
    for (path, (_, time)) in index.iter().filter(|(p, _)| p.starts_with(root)) {
        let input = source.join(path);
        let meta = fs::symlink_metadata(&input)?;
        if meta.is_dir() {
            continue;
        }
        if !meta.is_file() {
            return Err("源对象发生变化，请重新检查".into());
        }
        let key = path
            .strip_prefix(root)?
            .to_str()
            .ok_or("无效对象键")?
            .replace(std::path::MAIN_SEPARATOR, "/");
        let bytes = tokio::fs::read(&input).await?;
        if let Some((sum, len)) = expected.get(&key) {
            if *len != bytes.len() as i64 || *sum != store::checksum(&bytes) {
                return Err("源对象与登记的长度或校验和不符，未发布副本".into());
            }
        }
        out.put(&key, &bytes).await?;
        if out.get(&key).await? != bytes {
            return Err("加密对象回读不一致".into());
        }
        let file = fs::File::options().write(true).open(target.join(path))?;
        file.set_modified(*time)?;
        file.sync_all()?;
        copied += 1;
    }
    // Reopen the marker using the normal runtime path.
    LocalFsStore::new(target.join(root)).await?;
    Ok(copied)
}

async fn build(source: &Path, target: &Path, index: &Index) -> Result<Report> {
    export(source, target).await?;
    let pool = SqlitePoolOptions::new()
        .max_connections(1)
        .connect_with(options(&target.join(DATABASE))?.read_only(true))
        .await?;
    let tables = {
        let mut conn = pool.acquire().await?;
        verify(&mut conn, source).await?
    };
    let artifacts = sqlx::query_scalar("SELECT COUNT(*) FROM artifacts")
        .fetch_one(&pool)
        .await?;
    let snapshots = sqlx::query_scalar("SELECT COUNT(*) FROM artifact_snapshots")
        .fetch_one(&pool)
        .await?;
    let mut refs = db::referenced_blob_keys(&pool).await?;
    refs.extend(sqlx::query_scalar::<_,String>(
        "SELECT before_snapshot_key FROM artifact_history UNION SELECT after_snapshot_key FROM artifact_history"
    ).fetch_all(&pool).await?);
    for key in refs {
        let file = Path::new("blobs").join(&key);
        if !index.contains_key(&file) || !source.join(&file).is_file() {
            return Err("源库引用的快照、源文件或附件缺失".into());
        }
    }
    let records:Vec<(String,String,i64)> = sqlx::query_as(
        "SELECT object_key, checksum, size FROM artifact_blob_integrity UNION SELECT object_key, checksum, size FROM artifact_assets"
    ).fetch_all(&pool).await?;
    let mut digests = HashMap::new();
    for (key, sum, len) in records {
        if digests.insert(key, (sum, len)).is_some() {
            return Err("附件和对象校验记录不一致".into());
        }
    }
    pool.close().await;
    let blobs = copy_tree("blobs", index, source, target, &digests).await?;
    let backups = copy_tree("schema-backup", index, source, target, &HashMap::new()).await?;
    Ok(Report {
        tables,
        artifacts,
        snapshots,
        blobs,
        backups,
    })
}

/// No in-place conversion or key generation. Publish only a fully verified copy.
pub async fn create(source: &Path, destination: &Path) -> Result<Report> {
    if env::var_os("OO_DATABASE_URL").is_some() {
        return Err("此工具仅支持标准本地布局，请先取消 OO_DATABASE_URL 配置并核对源目录".into());
    }
    let source = source.canonicalize()?;
    let parent = destination.parent().ok_or("需要目标父目录")?;
    let parent = if parent.as_os_str().is_empty() {
        env::current_dir()?
    } else {
        parent.canonicalize()?
    };
    let destination = parent.join(destination.file_name().ok_or("目标名称不可用")?);
    if parent.starts_with(&source) || destination.symlink_metadata().is_ok() {
        return Err("目标必须位于源目录之外且不能已存在".into());
    }
    let key =
        PathBuf::from(env::var_os("OO_STORAGE_KEY_FILE").ok_or("请配置 OO_STORAGE_KEY_FILE")?)
            .canonicalize()?;
    if key.starts_with(&source) || !key.is_file() || key.metadata()?.len() != 64 {
        return Err("请使用源目录外的 64 字节密钥文件".into());
    }
    if !storage_cipher::enabled() {
        return Err("存储密钥配置无效".into());
    }
    let index = inventory(&source)?;
    let path = parent.join(format!(".office-copy-{}", uuid::Uuid::new_v4()));
    let mut builder = fs::DirBuilder::new();
    #[cfg(unix)]
    {
        use std::os::unix::fs::DirBuilderExt;
        builder.mode(0o700);
    }
    builder.create(&path)?;
    let mut stage = Stage(path);
    let report = build(&source, &stage.0, &index).await?;
    if inventory(&source)? != index {
        return Err("复制期间源数据已变化，请停服后重试".into());
    }
    if destination.symlink_metadata().is_ok() {
        return Err("目标目录已存在".into());
    }
    #[cfg(unix)]
    fs::File::open(&stage.0)?.sync_all()?;
    fs::rename(&stage.0, &destination)?;
    stage.0.clear();
    #[cfg(unix)]
    fs::File::open(parent)?.sync_all()?;
    Ok(report)
}
