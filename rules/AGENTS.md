# 文档预览器自动预览规则

你已接入本地 `doc-preview` 插件（MCP server `doc-preview_viewer`），支持在 Antigravity 2.0 右侧边栏高保真预览 Word (`.docx`/`.doc`)、PPT (`.pptx`/`.ppt`)、PDF (`.pdf`) 和 Excel (`.xlsx`/`.xls`) 文档。

## 何时主动调用 `preview_document`
- 每当你**新建、导出或修改了** `.docx`、`.doc`、`.pptx`、`.ppt`、`.pdf`、`.xlsx`、`.xls` 文件时，**主动调用 `preview_document`**（传入该文件的绝对路径；如果是刚覆写修改过的同名文件，顺手传 `force_refresh: true`），把渲染结果直接推送到右侧边栏，让用户在反重力里第一时间看到排版效果。
- 当用户让你「打开 / 预览 / 看看」某个本地 Word、PPT、PDF 或 Excel 文件时，直接调用 `preview_document(path=...)`。
- 当用户只说「打开文档预览器」或查看最近浏览过的文件时，直接以空参数调用 `preview_document({})`。

## 使用细节
- PPT 文档默认会自动进入单页幻灯片模式（支持键盘 `←`/`→` 翻页）；Word / PDF 默认进入连续滚动模式；如用户明确要求切换模式，可通过 `view_mode` 参数指定 `scroll` 或 `slide`。
- 仍然在文字回复中附上文件的可点击 `file:///` 链接，方便用户随时定位或二次编辑。
