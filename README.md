# WPSCopilot

WPS 桌面 JavaScript 加载项。侧栏有对话、Agent 和人工工具。文档读写都在加载项里通过 WPS JS API 完成，不使用 COM 或 Office 自动化。

写操作只作用于发送时冻结的选区或全文。切换文档、外部改动或无法确认是否已写入时会停止，不会自动重放。招标文件初稿需要你自己选择 `.docx` 模板（占位符如 `[项目名称]`）；未选择模板时不会生成，程序也不附带模板。

## 环境

需要 Node.js 20 以上，以及已安装的 WPS 文字。

```powershell
cd <本仓库检出目录>
npm ci
npm run build
powershell -NoProfile -ExecutionPolicy Bypass -File start.ps1 -Install
```

也可以双击 `启动WPSCopilot.cmd`。服务只监听本机 `127.0.0.1:38892`。加载项代码在 `src/addin`，本地服务在 `src/server.mjs`。功能区「WPSCopilot → 打开对话」。

模型由加载项直接调用兼容接口。在面板「模型」中填写名称、服务商、接口地址、模型名和密钥。密钥只保存在本机 `.local/model-settings.json`，不要提交 `.local`、`.env` 或日志。

`npm run build` 检查 JavaScript 语法，并生成能力目录与迁移状态。写工具是否开放取决于与当前源码哈希匹配的本机记录；本仓库不附带那些记录。

## 许可

MIT，版权 LeeGG。见 `LICENSE`。
