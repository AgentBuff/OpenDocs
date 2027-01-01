//! 服务入口。
//!
//! 配置全部来自环境变量，默认值让 `cargo run -p oo-server` 开箱可用：
//! - `OO_BIND`：监听地址，默认 `127.0.0.1:8787`
//! - `OO_DATA_DIR`：数据目录，默认 `./data`
//! - `OO_DATABASE_URL`：SQLite 连接串，默认 `sqlite://<数据目录>/open-office.db`
//! - `OO_SQLITE_JOURNAL_MODE`：本地磁盘默认 wal，可显式选择 delete
//! - `CORE_ISSUER`：AgentBuff Core OIDC Issuer，默认 `http://127.0.0.1:18000`
//! - `CORE_CLIENT_ID`：Public PKCE OIDC Client ID，默认 `agentbuff-office`
//! - `CORE_SCOPE`：OIDC Scope，默认 `openid profile email directory.read`
//! - `CORE_CONSOLE_URL`：Core 控制台入口地址，默认 `http://127.0.0.1:5170`
//! - `CORE_JWKS_TTL_SECONDS`：JWKS 缓存 TTL（秒），默认 `300`
//! - `OO_DIRECTORY_FILE`：启动时同步组织与部门成员的 JSON 文件
//! - `OO_DIRECTORY_REFRESH_SECONDS`：可选的目录刷新间隔，单位为秒
//! - `OO_DIRECTORY_MAX_AGE_SECONDS`：仅成员模式下可限制目录文件最长有效秒数
//! - `OO_STUDIO_CACHE_DIR`：加密版可选，数据目录外的私有临时目录
//! - `RUST_LOG`：日志级别，默认 `info`

use oo_server::auth::{jwks_ttl_from_env, CoreOidcVerifier, OidcPublicConfig};
use oo_server::directory_age::DirectoryAge;
use oo_server::store::{remove_unreferenced, LocalFsStore};
use oo_server::{build_router, db, AppState};
use std::sync::Arc;
use std::time::{Duration, SystemTime};
use tokio::io::AsyncReadExt;
use tracing_subscriber::EnvFilter;

#[tokio::main]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    tracing_subscriber::fmt()
        .with_env_filter(EnvFilter::try_from_default_env().unwrap_or_else(|_| "info".into()))
        .init();

    let bind = std::env::var("OO_BIND").unwrap_or_else(|_| "127.0.0.1:8787".into());
    // Check the exact address that will be bound before opening or migrating a database.
    let bind = tokio::net::lookup_host(bind)
        .await?
        .next()
        .ok_or("OO_BIND 没有可用的监听地址")?;

    let oidc_config = OidcPublicConfig::from_env()?;
    let jwks_ttl = jwks_ttl_from_env()?;
    let studio_secret = oo_server::studio::secret_from_env()?;
    let studio_enabled = studio_secret.is_some();
    let oidc = Arc::new(
        CoreOidcVerifier::new_remote(oidc_config.clone(), jwks_ttl)?
            .with_studio_secret(studio_secret)?,
    );

    let enforce_watermark = match std::env::var("OO_ENFORCE_WATERMARK") {
        Ok(value) if value == "1" => true,
        Ok(value) if value == "0" => false,
        Err(std::env::VarError::NotPresent) => false,
        _ => return Err("OO_ENFORCE_WATERMARK 须为 0 或 1".into()),
    };
    let require_directory_member = match std::env::var("OO_DIRECTORY_MEMBERS_ONLY") {
        Ok(value) if value == "1" => true,
        Ok(value) if value == "0" => false,
        Err(std::env::VarError::NotPresent) => false,
        _ => return Err("OO_DIRECTORY_MEMBERS_ONLY 须为 0 或 1".into()),
    };
    if require_directory_member && std::env::var_os("OO_DIRECTORY_FILE").is_none() {
        return Err("限制目录成员访问需要 OO_DIRECTORY_FILE".into());
    }
    #[cfg(feature = "encrypted-storage")]
    if std::env::var_os("OO_STORAGE_KEY_FILE").is_none() {
        return Err("加密版服务必须配置 OO_STORAGE_KEY_FILE".into());
    }
    let cache_dir = std::env::var_os("OO_STUDIO_CACHE_DIR").map(std::path::PathBuf::from);
    if cache_dir.is_some()
        && (!cfg!(feature = "encrypted-storage") || std::env::var_os("OO_DATABASE_URL").is_some())
    {
        return Err("跨进程 Studio 审阅需要加密构建和默认数据目录内的数据库".into());
    }
    let data_dir = std::env::var("OO_DATA_DIR").unwrap_or_else(|_| "./data".into());
    let database_url = std::env::var("OO_DATABASE_URL")
        .unwrap_or_else(|_| format!("sqlite://{data_dir}/open-office.db"));

    tokio::fs::create_dir_all(&data_dir).await?;
    if let Some(key) = std::env::var_os("OO_STORAGE_KEY_FILE") {
        if std::fs::canonicalize(key)?.starts_with(std::fs::canonicalize(&data_dir)?) {
            return Err("请将存储密钥文件放在 OO_DATA_DIR 之外".into());
        }
    }

    let journal = match std::env::var("OO_SQLITE_JOURNAL_MODE") {
        Ok(mode) => mode,
        Err(std::env::VarError::NotPresent) => "wal".into(),
        Err(error) => return Err(error.into()),
    };
    let directory_path = std::env::var_os("OO_DIRECTORY_FILE").map(std::path::PathBuf::from);
    let refresh = std::env::var("OO_DIRECTORY_REFRESH_SECONDS").map_or_else(
        |error| match error {
            std::env::VarError::NotPresent => Ok(None),
            _ => Err("OO_DIRECTORY_REFRESH_SECONDS 无效"),
        },
        |raw| {
            raw.parse::<std::num::NonZeroU32>()
                .map(Some)
                .map_err(|_| "OO_DIRECTORY_REFRESH_SECONDS 须为正整数")
        },
    )?;
    if refresh.is_some() && directory_path.is_none() {
        return Err("启用目录刷新需要 OO_DIRECTORY_FILE".into());
    }
    let max_age = match std::env::var("OO_DIRECTORY_MAX_AGE_SECONDS") {
        Err(std::env::VarError::NotPresent) => None,
        Ok(raw) => {
            let seconds = raw
                .parse::<std::num::NonZeroU32>()
                .map_err(|_| "OO_DIRECTORY_MAX_AGE_SECONDS 须为正整数")?;
            if !require_directory_member || refresh.is_none_or(|poll| poll >= seconds) {
                return Err("目录有效期须启用仅成员访问和定时刷新，且须大于刷新间隔".into());
            }
            Some(Duration::from_secs(seconds.get().into()))
        }
        Err(error) => return Err(error.into()),
    };
    let directory = match &directory_path {
        Some(path) => Some(read_directory(path, max_age.is_some()).await?),
        None => None,
    };
    let directory_age = match (&directory, max_age) {
        (Some(file), Some(limit)) => Some(Arc::new(DirectoryAge::new(file.modified, limit)?)),
        _ => None,
    };
    // Serialize startup migrations, directory publication, key marker creation
    // and optional garbage collection with other servers' snapshot writes.
    let write_lock = Arc::new(oo_server::write_lock::WriteLock::for_directory(
        std::path::Path::new(&data_dir),
    )?);
    let startup = write_lock.lock().await?;
    let pool = db::connect_online(&database_url, &journal).await?;
    oo_server::organization::configure(&pool, directory.as_ref().map(|file| file.bytes.as_slice()))
        .await?;
    let store = Arc::new(LocalFsStore::new(format!("{data_dir}/blobs")).await?);
    // SQL migration 无法读取文件系统里的旧历史对象，默认不猜测对象生命周期。
    // 完成离线历史登记/备份演练后，以 OO_ENABLE_BLOB_GC=1 显式开启回收。
    if matches!(
        std::env::var("OO_ENABLE_BLOB_GC").as_deref(),
        Ok("1") | Ok("true")
    ) {
        let referenced = db::referenced_blob_keys(&pool).await?;
        let removed = remove_unreferenced(store.as_ref(), &referenced).await?;
        tracing::info!(removed, "已完成未引用 Blob 回收");
    } else {
        tracing::info!("未执行未引用 Blob 回收；完成离线历史登记后设置 OO_ENABLE_BLOB_GC=1");
    }

    let state = AppState {
        pool,
        store,
        write_lock: write_lock.clone(),
        presence: Arc::new(tokio::sync::Mutex::new(
            oo_server::presence::PresenceStore::default(),
        )),
        oidc,
        enforce_watermark,
        require_directory_member,
        directory_age,
    };
    let (router, cache_pool) = match cache_dir {
        Some(dir) => match oo_server::build_shared_review_router(
            state.clone(),
            std::path::Path::new(&data_dir),
            &dir,
        )
        .await
        {
            Ok((router, cache)) => (router, Some(cache)),
            Err(error) => {
                state.pool.close().await;
                return Err(error);
            }
        },
        None => (build_router(state.clone()), None),
    };
    drop(startup);
    if let (Some(path), Some(interval), Some(previous)) = (directory_path, refresh, directory) {
        tokio::spawn(refresh_directory(state.clone(), path, interval, previous));
    }
    tokio::spawn(oo_server::reminders_worker(state.clone()));
    let pool = state.pool.clone();
    let (stop, mut closing) = tokio::sync::watch::channel(false);
    let app = router.layer(axum::Extension(closing.clone()));

    let listener = match tokio::net::TcpListener::bind(&bind).await {
        Ok(listener) => listener,
        Err(error) => {
            close_pools(pool, cache_pool).await?;
            return Err(error.into());
        }
    };
    tracing::info!(
        %bind,
        %data_dir,
        issuer = %oidc_config.issuer,
        client_id = %oidc_config.client_id,
        studio_gateway = studio_enabled,
        "open-office API 已启动（Core OIDC RS256 JWKS）"
    );

    // The launcher sends SIGTERM. Drain ordinary requests, end long-lived
    // event streams, and close SQLite before the process exits. Otherwise an
    // offline copy might be missing the last committed WAL transactions.
    let server = async move {
        axum::serve(listener, app)
            .with_graceful_shutdown(async move {
                shutdown_signal().await;
                stop.send_replace(true);
            })
            .await
    };
    tokio::pin!(server);
    let result = tokio::select! {
        result = &mut server => result,
        _ = closing.changed() => {
            match tokio::time::timeout(Duration::from_secs(10), &mut server).await {
                Ok(result) => result,
                Err(_) => {
                    tracing::warn!("等待请求结束超时，正在关闭数据库连接");
                    Ok(())
                }
            }
        }
    };
    close_pools(pool, cache_pool).await?;
    Ok(result?)
}

async fn close_pools(
    pool: sqlx::SqlitePool,
    cache: Option<sqlx::SqlitePool>,
) -> Result<(), tokio::time::error::Elapsed> {
    tokio::time::timeout(Duration::from_secs(6), async {
        let close_cache = async {
            if let Some(cache) = cache {
                cache.close().await;
            }
        };
        tokio::join!(pool.close(), close_cache);
    })
    .await
}

async fn shutdown_signal() {
    #[cfg(unix)]
    {
        use tokio::signal::unix::{signal, SignalKind};
        if let Ok(mut terminate) = signal(SignalKind::terminate()) {
            tokio::select! {
                _ = terminate.recv() => {},
                _ = tokio::signal::ctrl_c() => {},
            }
            tracing::info!("正在关闭……");
            return;
        }
    }
    if let Err(e) = tokio::signal::ctrl_c().await {
        tracing::error!(error = %e, "无法监听终止信号");
    }
    tracing::info!("正在关闭……");
}

struct DirectoryFile {
    bytes: Vec<u8>,
    modified: SystemTime,
}

async fn read_directory(path: &std::path::Path, track_age: bool) -> std::io::Result<DirectoryFile> {
    // Publishers replace the path atomically. Read the timestamp from the
    // same open file as the bytes so a concurrent rename cannot renew old data.
    let mut file = tokio::fs::File::open(path).await?;
    let modified = if track_age {
        file.metadata().await?.modified()?
    } else {
        SystemTime::UNIX_EPOCH
    };
    let mut bytes = Vec::new();
    file.read_to_end(&mut bytes).await?;
    Ok(DirectoryFile { bytes, modified })
}

async fn refresh_directory(
    state: AppState,
    path: std::path::PathBuf,
    interval: std::num::NonZeroU32,
    mut previous: DirectoryFile,
) {
    loop {
        tokio::time::sleep(std::time::Duration::from_secs(interval.get().into())).await;
        let next = match read_directory(&path, state.directory_age.is_some()).await {
            Ok(file) if file.modified == previous.modified && file.bytes == previous.bytes => {
                continue
            }
            Ok(file) => file,
            Err(error) => {
                tracing::warn!(%error, "无法读取组织目录，保留上一次成功的授权并等待重试");
                continue;
            }
        };
        let _guard = match state.write_lock.lock().await {
            Ok(guard) => guard,
            Err(error) => {
                tracing::warn!(%error, "无法取得写锁，稍后重试目录更新");
                continue;
            }
        };
        if let Some(age) = &state.directory_age {
            if age.check_update(next.modified).is_err() {
                tracing::warn!("目录时间无效、过期或未递增，拒绝更新");
                continue;
            }
        }
        if next.bytes != previous.bytes {
            if let Err(error) =
                oo_server::organization::configure(&state.pool, Some(&next.bytes)).await
            {
                tracing::warn!(%error, "组织目录更新失败，未延长有效期");
                continue;
            }
            tracing::info!("已同步组织目录");
        }
        if let Some(age) = &state.directory_age {
            if let Err(error) = age.publish(next.modified) {
                tracing::warn!(%error, "更新期间组织目录过期，未延长有效期");
            }
        }
        previous = next;
    }
}
