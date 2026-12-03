# 组件使用说明

## 集成入口

三个工作台分别位于 `src/components/docx/docxWorkbench.vue`、`src/components/xlsx/xlsxWorkbench.vue`、`src/components/pdf/pdfWorkbench.vue`。演示页面只负责传递 `settings`，不用复制业务逻辑。

```vue
<docxWorkbench :settings="options" :source-file="file" source-name="合同.docx" @document-change="receiveDocument" />
```

通用属性：`settings` 为部分功能覆盖对象，未传的字段使用唯一清单默认值；`sourceFile` 为 Blob/File，`sourceName` 为明确文件名。工作台自行解析同一份文件，父页面不要重复请求。

| 组件 | 事件 | 主要事件字段 |
| --- | --- | --- |
| docxWorkbench | document-change | file、name、regions |
| xlsxWorkbench | workbook-change | workbook、regions、name |
| pdfWorkbench | document-change | file、name、fields、regions |

工作区输出事件在文件载入时触发。填写状态保存在工作台内部，服务上传和 PDF 转换会导出当前填写结果。

## 功能配置

`featureSettings.js` 导出 `featureGroups`、`createSettings()`、`createWorkspaceOptions(workspace)`、`parseSettings(text)`、`serializeSettings(state)`、`isFeatureEnabled(workspace, settings, key)`。

```js
const state = createSettings()
state.settings.docx.convertPdf = true
state.settings.docx.batchPdf = true
const options = state.settings.docx
```

配置 JSON 为 `{ version: 1, activeWorkspace, panelVisible, settings: { docx, xlsx, pdf } }`。只接受约定字段及布尔开关；错误版本、未知工作区、未知开关或错误类型均拒绝导入。旧配置缺少新增开关时从默认值补齐。

所有键、分组和父级依赖以 `featureGroups` 为准：

- `enabled` 控制工作区，`importFile/preview/exportFile` 控制公共入口。
- DOCX 的 `generator*`、`schedule*`、`report*` 与模板图片项控制生成内容；`wordStructure/structure*` 控制结构对照；`editing/formatting/fontFamily/paragraphFormatting/history/pasteSource` 控制正文工具；`convertPdf/batchPdf/barcode/watermark` 控制 PDF 输出；`contractTemplate/contractVersions/contractExampleTemplate/contractStripRed` 控制合同模板库；`signingArea/signingDraw/signingText/signingMove/signingClear/signingTransfer/signingLocate/signingSealTypes` 控制签署区域标记。
- XLSX 的 `sample*`、`tableData*`、`htmlExport/htmlMerges`、`styled*` 控制原有示例与输出；`clipboard/locateCell/previewPagination/history` 控制新增工具；`planEntry/planTemplateDownload/planImport/planEmbeddedAttachments/planSampleRows/planEdit/planFilter/planExport` 控制采招计划录入。
- PDF 的 `sample*` 控制示例字段类型，`pageNavigation/resetChanges/regionTransfer/regionLocate/valueTransfer` 控制操作。
- 三类 `fileService/serverHealth/serverUpload/serverDownload/serviceReceive/serviceAutoDownload/serviceVerifyBytes` 控制服务行为。

父项关闭不修改保存的子状态。工作台计算有效状态并传给子组件，生成器接收 `settings` 时以中央面板为准；独立使用生成器且不传 `settings` 时可就地配置。

## DOCX 正文与 PDF

正文识别下划线、连续空格、带下划线的单空格、空表格和模板红字。模板红字能力可关闭；额外禁用区域优先。原文保护关闭后也不能改字段外结构。粘贴只保留安全字符格式，删除脚本、事件和外部图片。

历史在文件切换、历史能力切换或权限变更时重置，避免撤销修改新锁定的内容。重置填写本身可撤销。段落操作会检查整段原文保护；字符和段落格式通过 OOXML 回写，保留未修改节点和原文件部件。

`commonDialog/pdfOutputDialog.vue` 通过 `defineExpose({ setSource, open })` 暴露实例。父级首次点击时动态导入并等待 ref 实际挂载，先调用 `setSource({ file, name, identity, revision })` 再 `open()`。文件必须已包含填写值；相同文件身份与正文修订重开时保留结果。更换源或能力变化会取消未完成任务。

`convertDocxToPdf(file, { signal, onProgress })` 返回 PDF Blob；`decoratePdf(blob, options)` 单独附加条形码或水印；`runSequentialPdfBatch`、`createPdfBatchZip` 负责串行任务和 ZIP。任务期间提供取消与内存预算，宿主 iframe、画布和文件缓存按生命周期释放。

## XLSX 与 PDF 数据

XLSX 用 `readWorkbook/exportWorkbook` 保留多表、合并、数字格式和样式；`applyCellGrid` 对整个目标范围先校验再写入，避免粘贴一半失败。行操作保留公式、合并与保护限制。编辑区和预览按同一合并边界分页。

PDF 用 `readPdfDocument/exportPdfDocument` 读取实际 AcroForm 字段及原生只读属性；同一字段包含无法关联或旋转页控件时整体不开放，避免导出时破坏未展示控件。修改字段固化，未修改字段保留。

## 区域与文件校验

区域 JSON 使用 `{ version: 1, format: 'docx' | 'xlsx' | 'pdf', regions }`。页面区域包含 `id/page/x/y/width/height/disabled: true`，XLSX 包含 `id/sheetName/range: { s: { r, c }, e: { r, c } }` 以及显示用的 `start/end`。导入校验重复编号、坐标、页码和工作表，不跨格式导入。

Office 文件检查 ZIP 标识与必需部件，PDF 检查文件头并由 PDF-lib 解析。入口不会仅凭后缀接受文件；文件服务同样限制格式和 20 MB 大小。它不替代第三方 Office 的完整格式兼容性检查。

## 本地文件服务

`fileTransfer` 按首次打开加载，不自动请求。`getFile()` 返回 `{ file, name }`，在用户点击上传时获取最新数据；`received` 事件只在明确点击载入时触发。超时、关闭能力或离开工作区会取消请求；服务失败保留工作区原文件。

`GET /health` 返回服务状态，`GET /file?format=docx|xlsx|pdf` 返回明确的示例流，`POST /upload` 接受 multipart 的 `file` 并原字节回传。业务错误使用 JSON 和相应状态码，前端不会当作文档下载。
