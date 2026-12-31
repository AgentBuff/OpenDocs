//! Create an independently verified, encrypted Office data directory offline.
use std::{env, path::PathBuf, process::ExitCode};

const USAGE: &str = "用法：encrypt-office-copy <已停服的普通数据目录> <不存在的目标目录>\n通过 OO_STORAGE_KEY_FILE 指定独立的 64 字节密钥文件。只支持默认 open-office.db 布局。不会切换服务。";

#[tokio::main]
async fn main() -> ExitCode {
    let args: Vec<_> = env::args_os().skip(1).collect();
    if args.len() == 1 && (args[0] == "--help" || args[0] == "-h") {
        println!("{USAGE}");
        return ExitCode::SUCCESS;
    }
    if args.len() != 2 || args.iter().any(|v| v.is_empty()) {
        eprintln!("{USAGE}");
        return ExitCode::from(2);
    }
    match oo_server::encrypted_copy::create(&PathBuf::from(&args[0]), &PathBuf::from(&args[1]))
        .await
    {
        Ok(report) => {
            println!("已完成加密副本校验。数据表 {} 张，文件 {} 份，快照 {} 份，对象 {} 个，备份对象 {} 个。原库和服务配置保持不变。",
                report.tables, report.artifacts, report.snapshots, report.blobs, report.backups);
            ExitCode::SUCCESS
        }
        Err(err) => {
            eprintln!("未完成加密副本。{err}");
            ExitCode::FAILURE
        }
    }
}
