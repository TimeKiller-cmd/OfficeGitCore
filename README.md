# OfficeGitCore v0.4.1

离线的单文档版本管理。Rust 核心无第三方依赖；语义比较使用 Python 适配器，不启动 Office、不执行宏。

## 构建和验证

语义比较及其集成测试需要 Python 3.11+。Word 适配器只用标准库；运行全套测试还需 `openpyxl`、`python-pptx`、`lxml`。默认使用 PATH 中的 `python`；可用环境变量 `OFFICEGIT_PYTHON` 指定解释器（不含命令行参数）。

```powershell
cargo test --offline
foreach ($adapter in 'excel', 'ppt', 'visio', 'word') {
    Push-Location "adapters/$adapter"
    try { python -B -W error -m unittest discover -s tests }
    finally { Pop-Location }
}
cargo build --locked --offline --target-dir target
.\target\debug\officegit.exe --version
```

## 使用约定

- `officegit --help` 列出所有命令；`officegit <command> --help` 查看参数和示例。两种用法均可用 `-h`。
- `init --workspace <dir>` 初始化已有目录。其余命令默认使用当前目录；相对文档路径和导出路径以工作区为起点。
- `add` 登记文档，`commit` 创建快照并推进版本链。`--expected-head null` 表示预期尚无版本。时间戳为 Unix 毫秒。
- `export --rev <rev> --out <path>` 不覆盖已有路径；目标文件系统须支持硬链接。
- `commit` 默认检查 `.xlsx`、`.pptx`、`.vsdx`、`.docx` 的 ZIP 结构，不解压或校验内容。损坏或截断的包不写入快照，也不推进版本链。显式传入 `--allow-corrupt` 可按原始字节归档，并在 JSON 的 `warnings` 中返回 `CORRUPT_ARCHIVE` 告警。
- `restore --rev <rev>` 仅预览。加 `--apply <preview_id> --assume-closed` 才请求替换。预览有效期 5 分钟，替换并回读验证成功后才消耗令牌。文件占用导致替换失败时，关闭文件后可在有效期内用同一令牌重试。恢复不推进版本链。
- 恢复回读失败时保留原件快照，避免自动回滚覆盖其他程序的修改。备份位于 `.officegit/objects/<backupDigest>`。
- CLI 无法判断 Office 内存状态，`status` 始终报告 `unknown`，用户必须先关闭宿主。Windows 恢复时检查写句柄冲突，但不能保证排除其他程序并发重命名。
- 仓库锁用于协调同一仓库的 CLI 进程。异常退出可能留下锁；不要在仍有进程访问仓库时手动移除。仓库目录须由可信本地用户管理；本版没有崩溃事务自动回放。

## 比较已提交版本

```text
officegit log report.pptx --json
officegit diff report.pptx --from <rev1> --to <rev2> --json
```

从同一已登记文档的历史中选择两个 `rev_id`。此版本要求工作区中的文档路径仍存在，但不比较未提交的文件内容。可加 `--workspace <dir>`。命令校验对象摘要和大小，将 Office 快照复制到临时文件交给适配器，正常返回或报错时清理临时文件。

- Excel（`.xlsx`）：工作表、行、列、单元格值与公式；不计算公式。
- PowerPoint（`.pptx`）：幻灯片顺序、增删页、形状文字、表格、演讲者备注和嵌入图片的增删与替换；不比较图片位置、裁剪或外链内容。
- Visio（`.vsdx`）：形状位置、文字及连接端点。
- Word（`.docx`，返回 `format: "word"`）：历史版本及工作副本均支持比较正文段落、表格单元格与行、嵌入图片（按媒体 SHA-256）。位置从 1 开始。样式、脚注尾注、页眉页脚、修订、Zotero 域代码、公式和批注不作结构化比较。仅支持常见的 Transitional OOXML。
- 其他格式：比较快照字节，并报告变化前后的 SHA-256 和大小；不调用 Python。

`--json` 返回 v1 信封：成功时 `data` 包含版本标识、格式、`changes` 和 `unsupported`；未传该选项时直接输出数据对象。适配器失败会报错，不会悄悄回退。语义比较只覆盖各自支持的对象；空变化列表不等于文件字节相同。

本项目采用 MIT 许可，见 [LICENSE](LICENSE)。
