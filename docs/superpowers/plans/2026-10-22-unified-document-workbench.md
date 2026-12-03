# 文档工作台统一与扩展实施计划

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans to implement this plan task-by-task. 用户已明确授权直接实施，由当前会话执行，不转交任务，不再重复请求确认。

**Goal:** 一个工程承载现有及迁移的文档能力，所有能力接入可保存的控制面板，并提供可重复执行的测试。

**Architecture:** 保留 Vue 3 工作台和三类独立业务组件。以功能配置源连接面板、默认配置和组件；文档格式处理继续保留在各自业务目录；PDF 转换和非首屏弹窗按需加载。

**Tech Stack:** 当前 Vue 3、JavaScript、Vite、Element Plus、npm、Node 内置测试，沿用现有文档处理库。

**Spec:** `docs/superpowers/specs/2026-10-22-unified-document-workbench-design.md`

## 全局约束

- 保留已有改动和素材；参考合同项目只读；当前工作区保持 master，不提交、不推送、不转交任务。
- 不使用 gap、reactive；新增或修改的方法、computed、watch、生命周期回调有中文用途注释。
- 不默认生产打包；不推测业务字段；新转换、水印、条形码、批量功能默认关闭。
- 仅按确需安装依赖，使用现有 npm 和锁文件；弹窗等待真实实例挂载完成。

## 复核重点

- 配置损坏或含未知字段：明确校验，不污染设置或文档数据，归入任务 2。
- 关闭功能后旧快捷键或异步任务继续操作：行为层检查与取消，归入任务 3、4、5。
- 编辑长文档的空白、换行和混合格式：导出并回读 XML，归入任务 3。
- 连续换文件及切换功能导致输入丢失：过期任务隔离和保留已挂载实例，归入任务 2、3、5。
- 删除旧目录时误删独有素材或未提交代码：先快照、哈希清单和逐文件归并，归入任务 1、7。

## 任务 1：工程归并与素材保全

**Files:** 旧三个前端与旧 Node 服务、`public/examples/legacy/`、`docs/migration-inventory.json`。

**Interfaces:** 根 `src/` 为唯一前端，根 `server/fileService.js` 为唯一文件服务；素材清单包含原路径、保留路径与 SHA-256。

- [x] 保存当前非依赖文件快照到项目外，并记录分支和 Git 状态。
- [x] 核对旧组件差异，保留原生成、模板、下载和预览能力。
- [x] 迁入独有素材并按哈希核对；将已合并的旧工程完整迁入项目外备份。
- [x] 检查根锁文件唯一性、资源引用和素材清单。

## 任务 2：控制面板与配置保存

**Files:** `src/components/controlPanel/featureSettings.js`、`controlPanel.vue`、`src/App.vue`、三个 `workbenchOptions.js`、生成器组件、`tests/settings.test.mjs`。

**Interfaces:** `createSettings()`、`parseSettings(text)`、`serializeSettings(state)`、`featureGroups`；生成器通过 `settings` 接收内容开关，工作台保留部分配置覆盖能力。

- [x] 编写并运行配置往返、版本/类型/未知字段、默认值和独立实例测试，观察新增接口缺失的失败。
- [x] 建立唯一功能清单，接入全部原有及新增能力，包括生成内容子项。
- [x] 实现搜索、分组切换、配置导入导出、恢复默认、刷新恢复及错误提示。
- [x] 将已访问功能保留挂载；父级隐藏时保留子设置与输入。
- [x] 运行配置测试和源码检查。

## 任务 3：DOCX 标记、编辑和格式回写

**Files:** `src/components/docx/renderer/`、`bodyEditor/`、`formatToolbar/`、`regionMarker/`、`src/shared/editHistory.js`、`tests/document.test.mjs`、浏览器验收脚本。

**Interfaces:** 沿用 `prepareEditableDocument(file)`、`exportEditedDocument(prepared, values, formats, regions)`、现有编辑事件；新增历史记录器 `createEditHistory(initial)`。

- [x] 编写历史记录、红字/空白识别及输出结构回读测试并运行确认失败。
- [x] 从参考项目迁入必要的原文保护、红字规则、下划线空白、编号和区域判定逻辑。
- [x] 实现撤销重做、复制粘贴、中文输入和选区保护，开关在行为层同步生效。
- [x] 增加字符与段落格式，XML 回写保留图片、表格和未改动的原有节点。
- [x] 区域支持 JSON 导入导出和定位；验证文件切换、隐藏后恢复和下载回读。

## 任务 4：PDF 转换、条形码、水印及批量

**Files:** `src/components/pdf/documentOutput/`、`src/components/docx/commonDialog/`、DOCX/PDF 工作台、`tests/pdfOutput.test.mjs`。

**Interfaces:** `convertDocxToPdf(file, options)`、`decoratePdf(bytes, options)`、`encodeCode128(text)`、顺序批量任务；返回 Blob，任务使用 AbortSignal 和进度回调。

- [x] 编写 Code 128、旋转页定位、装饰输出、批量取消和缓存限制测试，观察失败。
- [x] 迁入并适配参考项目分页、条形码、串行批量逻辑；检查并按需加入 html2canvas-pro。
- [x] 实现按需加载的转换和批量弹窗，正常导出默认无水印或条形码。
- [x] 支持任务进度、取消、单份下载及 ZIP，任务取消或失败保留完成项。
- [x] 验证长表格、中文、旋转页、重复打开、关闭开关和资源释放。

## 任务 5：XLSX 与 PDF 现有流程扩展

**Files:** `src/components/xlsx/`、`src/components/pdf/`、`tests/workbook.test.mjs`、`tests/pdf.test.mjs`。

**Interfaces:** 沿用当前读取和导出方法；XLSX 批量粘贴先校验整个明确范围，PDF 区域使用约定 JSON 数据。

- [x] 编写跨表公式、权限、合并、批量粘贴原子性、历史记录及 PDF 表单元数据测试，运行失败用例。
- [x] XLSX 接入撤销重做、地址定位、范围复制粘贴及完整预览分页，保留现有行操作限制。
- [x] PDF 接入表单重置、区域 JSON 和定位；权限与导出开关联动。
- [x] 验证清空值、零值、中文、多页、刷新配置及工作区状态保留。

## 任务 6：文件服务与持久化测试

**Files:** `server/fileService.js`、`src/components/fileImport/`、`src/components/fileTransfer/`、`tests/fileService.test.mjs`、`package.json`、`scripts/check-source.mjs`。

**Interfaces:** 保留 `/health`、`/file?format=docx|xlsx|pdf`、`/upload`，增加明确格式内容验证；`npm test` 使用 `node --test`。

- [x] 将基线检查整理为实际测试集，补充伪装后缀、损坏内容、超限、服务关闭等测试并观察新增规则失败。
- [x] 完善文件内容、大小和后缀验证及错误状态清理，避免成功下载业务错误响应。
- [x] 扩展源码检查覆盖服务和新增模块，运行全部 Node 测试及源码检查。

## 任务 7：浏览器全流程与交付

**Files:** `tests/browser/`、`docs/acceptance-2026-10-22.md`、README、组件说明、设计和本计划。

- [x] 使用本地浏览器自动化执行三类文件主流程及全部面板开关、刷新和配置异常用例。
- [x] 下载并回读导出文件，记录中文、样式、区域、图片和分页结果，修复已定位失败。
- [x] 确认素材哈希、根工程唯一性、资源引用、分支和未提交状态。
- [x] 清理仅本次临时脚本和产物；保留交付测试，更新运行方法、开关和已知边界。
- [x] 记录实际测试数量、结果和未验证项；不宣称真实 Office 和任意第三方文档均已认证。

