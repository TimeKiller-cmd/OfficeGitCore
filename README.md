# OfficeGitCore v0.1.0

离线、零第三方依赖的单文档版本管理。文档只按原始字节处理，不解析 Office 文件、不执行宏。

## 构建和验证

```powershell
cargo test --locked --offline --target-dir target
cargo build --locked --offline --target-dir target
.\target\debug\officegit.exe --version
```

## 使用约定

- `init --workspace <dir>` 初始化已有目录。其余命令默认使用当前目录；相对文档路径和导出路径以工作区为起点。
- `add` 登记文档，`commit` 创建快照并推进版本链。`--expected-head null` 表示预期尚无版本。时间戳为 Unix 毫秒。
- `export --rev <rev> --out <path>` 不覆盖已有路径；目标文件系统须支持硬链接。
- `restore --rev <rev>` 仅预览。加 `--apply <preview_id> --assume-closed` 才请求替换。预览有效期 5 分钟，替换尝试前消耗令牌。恢复不推进版本链。
- 恢复回读失败时保留原件快照，避免自动回滚覆盖其他程序的修改。备份位于 `.officegit/objects/<backupDigest>`。
- CLI 无法判断 Office 内存状态，`status` 始终报告 `unknown`，用户必须先关闭宿主。Windows 恢复时检查写句柄冲突，但不能保证排除其他程序并发重命名。
- 仓库锁用于协调同一仓库的 CLI 进程。异常退出可能留下锁；不要在仍有进程访问仓库时手动移除。仓库目录须由可信本地用户管理；本版没有崩溃事务自动回放。
