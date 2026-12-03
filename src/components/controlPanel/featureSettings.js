// 功能定义是面板与默认值的唯一来源；parent 为所属能力，default=false 为默认关闭。
const commonItems = [{ key: 'importFile', label: '导入文件' }, { key: 'preview', label: '实时预览' }, { key: 'exportFile', label: '导出文件' }]
const serviceItems = [{ key: 'serverHealth', label: '文件服务连接检查', parent: 'fileService' }, { key: 'serviceReceive', label: '服务文件载入工作区', parent: 'fileService' }, { key: 'serviceAutoDownload', label: '服务回传自动下载', parent: 'fileService' }, { key: 'serviceVerifyBytes', label: '服务回传字节校验', parent: 'fileService' }, { key: 'fileService', label: '文件服务示例' }, { key: 'serverUpload', label: '后端上传与回传', parent: 'fileService' }, { key: 'serverDownload', label: '后端文件流下载', parent: 'fileService' }]
const regionItems = [{ key: 'regionTransfer', label: '区域配置导入导出', parent: 'marking' }, { key: 'regionLocate', label: '权限区域定位', parent: 'marking' }]
const outputItems = [{ key: 'barcode', label: 'PDF 条形码', parent: 'exportFile', default: false }, { key: 'watermark', label: 'PDF 水印', parent: 'exportFile', default: false }]
/** 创建明确的功能定义，避免同一组重复声明字段。 */
const items = (entries) => entries.map(([key, label, parent, defaultValue = true]) => ({ key, label, parent, default: defaultValue }))
/** 为生成内容附加明确前缀，不混用不同生成器的同名字段。 */
const contentGroup = (title, parent, prefix, entries) => ({ title, parent, items: entries.map(([key, label, defaultValue = true, dependency = parent]) => ({ key: `${prefix}${key[0].toUpperCase()}${key.slice(1)}`, label, parent: dependency, default: defaultValue })) })
export const featureGroups = {
  docx: [
    { title: '文件与预览', items: commonItems },
    { title: '文档能力', items: items([['generator', '文档生成示例'], ['templater', '模板变量填充'], ['schedule', '原排班表示例'], ['reportTemplate', '原报告模板填充'], ['wordStructure', 'Word 正误结构对照'], ['marking', '区域权限标记'], ['editing', '合同正文编辑'], ['contractTemplate', '合同模板库'], ['signingArea', '合同签署区域标记']]) },
    { title: '合同模板工具', items: items([['contractVersions', '模板版本与派生', 'contractTemplate'], ['contractExampleTemplate', '示例模板生成', 'contractTemplate'], ['contractStripRed', '生成时清理红字', 'contractTemplate', false]]) },
    { title: '签署区域工具', items: items([['signingDraw', '拖框标记签署区域', 'signingArea'], ['signingText', '选择文字标记', 'signingArea'], ['signingMove', '移动与调整签署区域', 'signingArea'], ['signingClear', '清空签署区域', 'signingArea'], ['signingTransfer', '签署配置导入导出', 'signingArea'], ['signingLocate', '签署区域定位', 'signingArea'], ['signingSealTypes', '印章类别选择', 'signingArea']]) },
    { title: '编辑设置', items: items([['lockOriginal', '保护模板原有文字', 'editing'], ['redTextEditing', '允许编辑模板红字', 'editing'], ['formatting', '文字格式工具', 'editing'], ['fontFamily', '字体与高级字符样式', 'formatting'], ['paragraphFormatting', '段落、列表与缩进', 'formatting'], ['history', '正文撤销与重做', 'editing'], ['pasteSource', '保留粘贴源格式', 'editing'], ['regionList', '区域配置列表', 'marking'], ['scrollSync', '编辑与预览滚动同步'], ['resetChanges', '重置填写', 'editing']]) },
    { title: '标记工具', items: [...items([['drawing', '拖框标记', 'marking'], ['textSelection', '选择文字标记', 'marking'], ['moveResize', '移动与调整区域', 'marking'], ['clearRegions', '清空区域', 'marking']]), ...regionItems] },
    { title: '导出方式', items: [...items([['exportOriginal', '原 DOCX 文件', 'exportFile'], ['exportMarked', '权限标记文件', 'exportFile'], ['exportEdited', '正文填写结果', 'exportFile'], ['convertPdf', 'DOCX 转 PDF', 'exportFile', false], ['batchPdf', '批量 PDF 与 ZIP', 'convertPdf', false]]), ...outputItems] },
    contentGroup('文档生成内容', 'generator', 'generator', [['header', '生成页眉'], ['footer', '生成页脚与页码'], ['headings', '生成多级标题'], ['toc', '生成自动目录', false], ['textStyles', '生成丰富字符样式'], ['tables', '生成表格'], ['mergedCells', '生成合并单元格', true, 'generatorTables'], ['lists', '生成编号与项目列表'], ['hyperlinks', '生成外部链接'], ['bookmarks', '生成书签与跳转'], ['images', '生成图片'], ['pageBreak', '生成分页符'], ['landscape', '生成横向页面', false]]),
    contentGroup('排班生成内容', 'schedule', 'schedule', [['header', '排班页眉'], ['footer', '排班页脚'], ['tables', '排班表格'], ['multiline', '排班多行文字'], ['weekendMerge', '周末横向合并', true, 'scheduleTables'], ['verticalMerge', '纵向合并示例', true, 'scheduleTables'], ['images', '排班正文图片'], ['headerImage', '浮动页眉图片', true, 'scheduleHeader'], ['secondPage', '第二张表与分页'], ['styles', '排班单元格底色'], ['borders', '排班表格边框'], ['links', '排班书签与超链接'], ['landscape', '排班横向页面', false]]),
    { title: '结构对照工具', items: items([['structureCorrect', '正确结构示例生成', 'wordStructure'], ['structureInspect', 'DOCX 正文结构检查', 'wordStructure'], ['structureBroken', '历史错误样本下载', 'wordStructure', false]]) },
    { title: '模板填充内容', items: items([['templateImages', '模板图片填充', 'templater', false], ['templateExample', '变量示例模板下载', 'templater'], ['reportTemplateDownload', '原报告模板下载', 'reportTemplate'], ['reportLines', '报告多行文字', 'reportTemplate'], ['reportItems', '报告循环列表', 'reportTemplate'], ['reportImages', '报告循环图片', 'reportTemplate', false]]) },
    { title: '文件服务', items: serviceItems },
  ],
  xlsx: [
    { title: '文件与预览', items: commonItems },
    { title: '工作表能力', items: items([['sample', '示例工作簿生成'], ['tableExamples', '原表格导出示例'], ['tableData', '原表格数据编辑', 'tableExamples'], ['htmlExport', 'HTML 表格直接导出', 'tableExamples'], ['styledExport', '原样式表格导出', 'tableExamples'], ['marking', '单元格区域权限'], ['editing', '单元格编辑'], ['multiSheet', '多工作表切换'], ['planEntry', '采招计划录入']]) },
    { title: '采招计划功能', items: items([['planTemplateDownload', '导入模板下载', 'planEntry'], ['planImport', '计划明细导入', 'planEntry'], ['planEmbeddedAttachments', '内嵌附件解析与写入', 'planEntry'], ['planSampleRows', '示例计划数据', 'planEntry'], ['planEdit', '明细行内编辑', 'planEntry'], ['planFilter', '明细搜索过滤', 'planEntry'], ['planExport', '审批导出', 'planEntry']]) },
    { title: '编辑设置', items: [...items([['lockOriginal', '保护模板原有内容', 'editing'], ['formatting', '单元格格式设置', 'editing'], ['history', '单元格撤销与重做', 'editing'], ['clipboard', '范围复制与粘贴', 'editing'], ['locateCell', '单元格地址定位'], ['previewPagination', '完整表格预览分页', 'preview'], ['addRows', '新增空白行', 'editing'], ['removeRows', '删除选中行', 'editing'], ['clearRegions', '清空范围', 'marking']]), regionItems[0]] },
    { title: '原表格内容', items: items([['tableDataEdit', '编辑原表格数据', 'tableData'], ['tableDataSort', '原表格数值排序', 'tableData'], ['tableDataAdd', '新增原表格数据行', 'tableDataEdit'], ['tableDataRemove', '删除原表格数据行', 'tableDataEdit'], ['htmlMerges', 'HTML 表格交替合并', 'htmlExport']]) },
    contentGroup('样式表格输出内容', 'styledExport', 'styled', [['styles', '原表格单元格样式'], ['merges', '原表格表头与数据合并'], ['borders', '原表格四边边框', true, 'styledStyles'], ['bold', '原表格加粗', true, 'styledStyles'], ['italic', '原表格斜体', true, 'styledStyles'], ['underline', '原表格下划线', true, 'styledStyles'], ['wrap', '原表格自动换行', true, 'styledStyles'], ['dimensions', '原表格列宽与行高']]),
    contentGroup('工作簿生成内容', 'sample', 'sample', [['styles', '生成表头字体与边框'], ['merges', '生成合并单元格'], ['multiSheet', '生成多工作表'], ['formulas', '生成公式示例', true, 'sampleMultiSheet'], ['numbers', '生成金额数字格式', true, 'sampleMultiSheet']]),
    { title: '文件服务', items: serviceItems },
  ],
  pdf: [
    { title: '文件与预览', items: commonItems },
    { title: 'PDF 能力', items: items([['sample', '示例表单生成'], ['marking', '区域权限标记'], ['editing', 'PDF 表单填写'], ['resetChanges', '重置表单填写', 'editing']]) },
    { title: '预览与标记', items: [...items([['regionList', '区域配置列表', 'marking'], ['thumbnails', '页面缩略图'], ['zoom', '缩放与适合宽度'], ['pageNavigation', 'PDF 页码定位'], ['clearRegions', '清空区域', 'marking'], ['valueTransfer', '填写值导入导出']]), ...regionItems] },
    { title: '导出方式', items: [...items([['exportOriginal', '原 PDF 文件', 'exportFile'], ['exportEdited', '表单填写与标记结果', 'exportFile']]), ...outputItems] },
    contentGroup('PDF 表单生成内容', 'sample', 'sample', [['textFields', '生成文字字段'], ['checkbox', '生成复选框'], ['dropdown', '生成下拉框'], ['multiPage', '生成附页']]),
    { title: '文件服务', items: serviceItems },
  ],
}
export const settingsStorageKey = 'document-workbench-settings-v1'
/** 从唯一清单创建独立默认值，不在组件之间共享可变对象。 */
export const createWorkspaceOptions = (workspace) => Object.fromEntries([['enabled', true], ...featureGroups[workspace].flatMap(group => group.items.map(item => [item.key, item.default !== false]))])
/** 创建仅含开关与界面状态的配置，不保存用户文档。 */
export const createSettings = () => ({ version: 1, activeWorkspace: 'docx', panelVisible: true, settings: { docx: createWorkspaceOptions('docx'), xlsx: createWorkspaceOptions('xlsx'), pdf: createWorkspaceOptions('pdf') } })
/** 严格校验外部 JSON，未知字段和错误类型不得进入运行配置。 */
export const parseSettings = (text) => {
  const input = JSON.parse(text), defaults = createSettings()
  if (!input || typeof input !== 'object' || Array.isArray(input) || input.version !== 1) throw new Error('配置版本或结构不正确')
  if (Object.keys(input).some(key => !Object.hasOwn(defaults, key))) throw new Error('配置包含未知字段')
  if (!Object.hasOwn(defaults.settings, input.activeWorkspace) || typeof input.panelVisible !== 'boolean') throw new Error('工作区或面板配置不正确')
  if (!input.settings || typeof input.settings !== 'object' || Array.isArray(input.settings)) throw new Error('缺少功能设置')
  if (Object.keys(input.settings).some(key => !Object.hasOwn(defaults.settings, key))) throw new Error('配置包含未知工作区')
  for (const workspace of Object.keys(defaults.settings)) {
    const options = input.settings[workspace]
    if (!options || typeof options !== 'object' || Array.isArray(options)) throw new Error(`缺少 ${workspace} 配置`)
    for (const [key, value] of Object.entries(options)) {
      if (!Object.hasOwn(defaults.settings[workspace], key) || typeof value !== 'boolean') throw new Error(`${workspace}.${key} 不是有效布尔开关`)
      defaults.settings[workspace][key] = value
    }
  }
  return { ...defaults, activeWorkspace: input.activeWorkspace, panelVisible: input.panelVisible }
}
/** 导出经过校验的有限配置，防止正文或其他属性被意外保存。 */
export const serializeSettings = ({ version, activeWorkspace, panelVisible, settings }) => JSON.stringify(parseSettings(JSON.stringify({ version, activeWorkspace, panelVisible, settings })), null, 2)
/** 检查当前开关和全部父级，保留子状态但不绕过已关闭的父级。 */
export const isFeatureEnabled = (workspace, settings, key) => {
  if (settings.enabled === false || settings[key] === false) return false
  const item = featureGroups[workspace].flatMap(group => group.items).find(option => option.key === key)
  return !item?.parent || isFeatureEnabled(workspace, settings, item.parent)
}
