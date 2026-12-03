# 文档工作台设计

目标：将根应用迁移为 Vite + Vue 3，按功能目录提供独立 Vue 组件，演示页面只展示组件调用方式。DOCX、XLSX、PDF 工作台负责组合各自的生成、导入、标记、填写、预览与导出能力。

参考合同项目 `TemplateRegionEditor.vue` 和 `ContractDocumentEditor.vue` 的布局、权限提示和按页比例坐标：原文默认只读，空白填写处允许额外禁用。DOCX 权限元数据沿用 `word/contract-regions.json`。

根 `App.vue` 管理切换和功能开关，使用 KeepAlive 保存工作区状态。大型功能组件和库按需加载；各工作台可通过 `sourceFile`、`sourceName`、`settings` 独立使用。公共逻辑只保留下载和区域计算，各类型文件处理放在对应功能目录内。

功能清单、最终目录结构和限制以根 README、`docs/component-usage.md` 为准。后续用户授权三个原前端也迁移到 Vue 3 + Vite，实施范围见 `../plans/2026-10-09-legacy-vue3-migration.md`；原 Node 服务及用户已有文件保留，不提交或推送代码。

验证采用源文件编译检查、浏览器实际交互、下载文件结构回读；按照用户约定不默认运行生产打包。临时测试与产物验收后清理。
