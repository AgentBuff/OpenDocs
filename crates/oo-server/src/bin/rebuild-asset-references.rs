//! Usage: rebuild-asset-references [data-dir] --apply (stop writers first).
use oo_server::asset_lifetime::rebuild_snapshot_asset_references;
use oo_server::db;
use oo_server::store::LocalFsStore;

#[tokio::main]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut data_dir = std::env::var("OO_DATA_DIR").unwrap_or_else(|_| "./data".into());
    let mut apply = false;
    for argument in std::env::args().skip(1) {
        match argument.as_str() {
            "--apply" => apply = true,
            "--help" | "-h" => {
                println!("用法：rebuild-asset-references [data-dir] --apply；运行前停止服务与 GC，先迁移旧 snapshot schema。");
                return Ok(());
            }
            _ => data_dir = argument,
        }
    }
    let pool = db::connect(&format!("sqlite://{data_dir}/open-office.db")).await?;
    if !apply {
        let count = db::unindexed_artifact_snapshot_keys(&pool).await?.len();
        println!("{count} 个保留 snapshot 待回填；停止服务与 GC 后传入 --apply。未完成回填的 Artifact 资产删除与 GC 保持禁用。");
        return Ok(());
    }
    let store = LocalFsStore::new(format!("{data_dir}/blobs")).await?;
    let indexed = rebuild_snapshot_asset_references(&pool, &store).await?;
    println!("已回填 {indexed} 个 snapshot 的资产引用；重复运行安全。");
    Ok(())
}
