// 采招计划导入模板生成：表头、级联下拉校验、失配标红、填写说明与参考副表全部由列定义生成。
// 移植自采招平台 master 分支 planImportTemplate.mjs，jszip 改为按需加载。

const xlsxMimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

// 模板各工作表名称，导入解析时优先读取第一个非隐藏工作表。
export const planImportSheetName = '计划明细'
export const planImportGuideSheetName = '填写说明'
export const planImportDepartmentSheetName = '部门编码参考'
export const planImportCategorySheetName = '分类目录参考'
// 模板下拉选项存放的隐藏工作表名称，保持数据表干净。
export const planImportOptionsSheetName = '选项'
// 业务大类/业务中类级联下拉列表存放的隐藏工作表名称。
export const planImportCascadeSheetName = '级联目录'

// 校验下拉应用到第 2000 行，覆盖手工批量录入的常见规模。
const planImportValidationLastRow = 2000
// 表头行行高与底色，加粗居中展示。
const planImportHeaderRowHeight = 28
const planImportHeaderFill = 'FFDCE6F1'
// 分类目录参考名称列的纵向居中样式，合并单元格后名称居中展示。
const planImportCenterStyleIndex = 2
// 失配标记的差异化样式索引（浅红底深红字，Excel“差”样式配色）。
const planImportFlagDxfIndex = 0

/*
 * 采购计划导入模板列定义，表头与计划明细弹窗字段保持一致。
 * required / note 用于生成“填写说明”工作表的字段说明，与数据列同步维护。
 * kind 取值：text 文本、amount 金额、month 年月、option 枚举、departments 经办部门、
 * businessType 业务类型根、businessLarge/businessMedium 分类层级、
 * lineDepartments 条线部门多选、attachments 附件名称。
 */
export const planImportColumnDefs = [
  { header: '计划名称', field: '基本信息_计划名称', kind: 'text', width: 24, required: '必填', note: '文本。' },
  { header: '经办部门', field: '基本信息_经办部门', kind: 'departments', width: 24, required: '必填', note: '部门名称或组织编码（如 CM10），以下拉选项为准，自动带出单位名称。' },
  { header: '计划类型', field: '基本信息_计划类型', kind: 'option', list: 'planTypes', width: 14, required: '必填', note: '年度计划 / 年中增补计划。' },
  { header: '采购组织形式', field: '基本信息_采购组织形式', kind: 'option', list: 'orgForms', width: 16, required: '必填', note: '集中采购 / 框架协议采购 / 分散采购 / 战略采购。' },
  { header: '业务类型', field: '基本信息_业务类型', kind: 'businessType', width: 18, required: '必填', note: '分类门类名称（如：服务），须与分类目录一致。' },
  { header: '业务大类', field: '基本信息_业务大类Code', kind: 'businessLarge', width: 20, required: '必填', note: '先选业务类型，再从该门类下的大类中选择；如需多个用“、”分隔，最多 3 个。' },
  { header: '业务中类', field: '基本信息_业务中类Code', kind: 'businessMedium', width: 20, required: '必填', note: '先选业务大类，再从该大类下的中类中选择；如需多个用“、”分隔，最多 3 个。' },
  { header: '招标方式', field: '基本信息_采购方式', kind: 'option', list: 'transactionMethods', width: 12, required: '必填', note: '公开招标 / 邀请招标 / 比选 / 单一来源。' },
  { header: '投标人主要资格条件', field: '基本信息_投标人主要资格条件', kind: 'text', width: 28, required: '条件必填', note: '招标方式为公开招标、邀请招标时必填。' },
  { header: '计划内容说明', field: '基本信息_计划内容说明', kind: 'text', width: 34, required: '必填', note: '文本。' },
  { header: '计划启动时间', field: '基本信息_计划启动时间', kind: 'month', width: 14, required: '必填', note: '日期 yyyy-MM-dd 或年月 yyyy-MM（如 2026-03）。' },
  { header: '估算含税金额（元）', field: '基本信息_估算含税金额', kind: 'amount', width: 16, required: '必填', note: '非负数字，最多两位小数。' },
  { header: '拟采招覆盖期限', field: '基本信息_拟采招覆盖期限', kind: 'option', list: 'coveragePeriods', width: 16, required: '必填', note: '一年 ~ 五年 / 一事一议。' },
  { header: '实施方式', field: '基本信息_实施方式', kind: 'option', list: 'implementations', width: 16, required: '必填', note: '目录入围采招 / 二阶段招标-一阶段 / 二阶段招标-二阶段 / 直接采招。' },
  { header: '是否有关联同类型历史采招结果', field: '采购属性信息_是否有关联同类型历史采招结果', kind: 'option', list: 'historyRelations', width: 26, required: '必填', note: '是 / 否 / 25年之前项目。' },
  { header: '关联同类型历史采招结果', field: '采购属性信息_关联同类型历史采招结果Name', kind: 'historyResult', width: 24, required: '条件必填', note: '从下拉选择历史采招结果名称，导入时按名称自动匹配；选“25年之前项目”时也可手工填写。' },
  { header: '集中采购', field: '采购属性信息_是否集中采购', kind: 'option', list: 'yesNoText', width: 10, required: '必填', note: '是 / 否。' },
  { header: '是否年度打捆招标', field: '采购属性信息_是否年度打捆招标', kind: 'option', list: 'yesNoBoolean', width: 16, required: '条件必填', note: '工程类且关联历史结果为“是”或“25年之前项目”时必填。' },
  { header: '对应预算表名称', field: '采购属性信息_对应预算表名称', kind: 'option', list: 'budgetTables', width: 20, required: '选填', note: '按预算表下拉名称填写。' },
  { header: '对口集团条线部门', field: '采购属性信息_对口集团条线部门', kind: 'lineDepartments', width: 24, required: '必填', note: '部门名称或组织编码（如 SR10），多个用“、”分隔。' },
  { header: '是否已完成事项审核', field: '年中增补计划专用字段_是否已完成事项审核', kind: 'option', list: 'yesNoBoolean', width: 18, required: '条件必填', note: '计划类型为年中增补计划时必填。' },
  { header: '是否已完成预算申请', field: '年中增补计划专用字段_是否已完成预算申请', kind: 'option', list: 'yesNoBoolean', width: 18, required: '条件必填', note: '计划类型为年中增补计划时必填。' },
  { header: '新增理由', field: '年中增补计划专用字段_新增理由', kind: 'option', list: 'additionReasons', width: 14, required: '条件必填', note: '计划类型为年中增补计划时必填。' },
  { header: '单一来源理由', field: '单一来源采购专用字段_单一来源理由', kind: 'option', list: 'singleSourceReasons', width: 34, required: '条件必填', note: '招标方式为单一来源时必填。' },
  { header: '单一来源签订公司', field: '单一来源采购专用字段_单一来源签订公司', kind: 'text', width: 20, required: '条件必填', note: '招标方式为单一来源时必填。' },
  { header: '是否上级下发采购计划', field: '其他信息_是否上级下发采购计划', kind: 'option', list: 'yesNoText', width: 18, required: '选填', note: '是 / 否；选“是”时附件必填（在页面上传）。' },
  { header: '备注', field: '其他信息_备注', kind: 'text', width: 28, required: '选填', note: '文本。' },
  { header: '附件', kind: 'attachments', width: 28, required: '条件必填', note: '支持两种方式：① 在单元格中插入文件对象（插入-对象-由文件创建），导入时自动提取为附件；② 仅填写文件名（多个用“、”分隔）作记录，导入后需重新挂接文件。' },
]

// 转义 XML 保留字符并移除 XML 1.0 不允许的控制字符。
export function escapeXml(value) {
  const sourceText = String(value)
  let xmlSafeText = ''
  for (let index = 0; index < sourceText.length; index += 1) {
    const characterCode = sourceText.charCodeAt(index)
    if (characterCode >= 0xD800 && characterCode <= 0xDBFF) {
      const nextCharacterCode = sourceText.charCodeAt(index + 1)
      if (nextCharacterCode >= 0xDC00 && nextCharacterCode <= 0xDFFF) {
        xmlSafeText += sourceText.slice(index, index + 2)
        index += 1
      }
      continue
    }
    if (characterCode >= 0xDC00 && characterCode <= 0xDFFF) continue

    const isAllowedWhitespace = characterCode === 0x09 || characterCode === 0x0A || characterCode === 0x0D
    const isValidXmlCharacter = characterCode >= 0x20 && characterCode !== 0xFFFE && characterCode !== 0xFFFF
    if (isAllowedWhitespace || isValidXmlCharacter) xmlSafeText += sourceText.charAt(index)
  }
  return xmlSafeText
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;')
}

// 将从 1 开始的列号转换为 Excel 使用的 A、B、AA 等列名。
export function getExcelColumnName(columnNumber) {
  let currentNumber = columnNumber
  let columnName = ''
  while (currentNumber > 0) {
    const remainder = (currentNumber - 1) % 26
    columnName = String.fromCharCode(65 + remainder) + columnName
    currentNumber = Math.floor((currentNumber - 1) / 26)
  }
  return columnName
}

// 提取选项的可展示标签，兼容字符串和 label/value、组织对象结构。
function getOptionLabels(options = []) {
  return options
    .map(item => {
      if (item === null || item === undefined) return ''
      if (typeof item !== 'object') return String(item)
      return String(item.label ?? item.orgName ?? item.orgText ?? item.value ?? item.orgCode ?? '')
    })
    .filter(Boolean)
}

/*
 * 由分类目录构建业务大类/业务中类的级联下拉列表。
 * 采用经典二级联动命名法：区域名直接取上级文本（门类名/大类名），
 * 数据表公式用 INDIRECT(上级单元格) 引用对应区域，供 WPS/Excel 下拉渲染。
 * Excel 定义名称不允许全角括号等字符，区域名统一剔除。
 */
export function sanitizeCascadeListName(label) {
  return String(label ?? '').replace(/[（）\s/?*[\]:]/g, '')
}

export function buildBusinessCascadeLists(config = {}) {
  const businessTypes = config.businessTypes || []
  const referenceTree = (config.businessCategoryReference || []).length ? config.businessCategoryReference : businessTypes
  const readChildLabels = nodes => (nodes || [])
    .filter(node => node && node.value !== undefined)
    .map(node => String(node.label ?? node.value))
    .filter(Boolean)
  const usedNames = new Set()
  const lists = []
  const registerList = (rawName, labels) => {
    const name = sanitizeCascadeListName(rawName)
    if (!name || usedNames.has(name) || !labels.length) return
    usedNames.add(name)
    lists.push({ name, labels })
  }
  businessTypes.forEach(root => {
    const referenceRoot = (referenceTree || []).find(item => String(item?.value) === String(root?.value))
    const largeNodes = (referenceRoot?.children || []).filter(node => node && node.value !== undefined)
    // 业务类型下拉展示的是 businessTypes 的名称，区域名必须与它一致，选择后才能按文本命中。
    registerList(String(root?.label ?? root?.value ?? ''), largeNodes.map(node => String(node.label ?? node.value)))
    largeNodes.forEach(largeNode => {
      registerList(String(largeNode.label ?? largeNode.value ?? ''), readChildLabels(largeNode.children))
    })
  })
  return lists
}

// 读取列定义对应的选项数组；业务大类/业务中类不走扁平列表，由级联下拉承担。
function getColumnOptions(column, { lists = {}, departments = [], businessTypes = [], lineDepartments = [], businessCategoryReference = [], historyResultNames = [] }) {
  if (column.kind === 'departments') return departments || []
  if (column.kind === 'historyResult') return historyResultNames || []
  if (column.kind === 'businessType') return businessTypes || []
  if (column.kind === 'lineDepartments') return lineDepartments || []
  if (column.list) return lists?.[column.list] || []
  return []
}

// 为带选项的列分配隐藏选项表的列位，返回分配结果。
export function allocateOptionColumns(config) {
  const allocations = []
  planImportColumnDefs.forEach((column, index) => {
    const labels = getOptionLabels(getColumnOptions(column, config))
    if (!labels.length) return
    allocations.push({ column, columnIndex: index, labels, optionColumnNumber: allocations.length + 1 })
  })
  return allocations
}

// 表头行 XML：加粗、加高并填充底色。
export function createHeaderRowXml(headerTexts) {
  const cells = headerTexts.map((header, index) => `<c r="${getExcelColumnName(index + 1)}1" s="1" t="inlineStr"><is><t xml:space="preserve">${escapeXml(header)}</t></is></c>`)
  return `<row r="1" ht="${planImportHeaderRowHeight}" customHeight="1">${cells.join('')}</row>`
}

// 按列分配结果生成下拉校验节点，选项列与隐藏表一一对应；extraValidations 为级联下拉等追加节点。
export function createDataValidationsXml(allocations, extraValidations = '') {
  const validations = allocations.map(allocation => {
    const columnLetter = getExcelColumnName(allocation.columnIndex + 1)
    const optionColumn = getExcelColumnName(allocation.optionColumnNumber)
    // 历史采招结果下拉不阻止手工输入：“25年之前项目”仍需手工填写名称。
    const strict = allocation.column.kind === 'historyResult' ? 0 : 1
    return `<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="${strict}" sqref="${columnLetter}2:${columnLetter}${planImportValidationLastRow}"><formula1>'${escapeXml(planImportOptionsSheetName)}'!$${optionColumn}$2:$${optionColumn}$${allocation.labels.length + 1}</formula1></dataValidation>`
  }).join('')
  const allValidations = validations + extraValidations
  const count = allocations.length + (extraValidations.match(/<dataValidation\b/g) || []).length
  return allValidations ? `<dataValidations count="${count}">${allValidations}</dataValidations>` : ''
}

/*
 * 生成业务大类/业务中类的级联下拉校验节点（经典二级联动写法）。
 * 命名区域直接以上级文本命名，公式用裸 INDIRECT(上级单元格) 命中对应区域。
 * 公式必须保持裸 INDIRECT(上级单元格)：WPS 下拉对 IFERROR/IF/MATCH
 * 拼接包裹的公式无法解析出选项列表，任何包裹都会破坏级联。
 * 上级为空或文本无对应区域时公式报错，下拉自然呈现为无可选项。
 */
export function createCascadeValidationsXml(config = {}, allocations = [], lists = []) {
  const typeColumnIndex = planImportColumnDefs.findIndex(column => column.kind === 'businessType')
  const largeColumnIndex = planImportColumnDefs.findIndex(column => column.kind === 'businessLarge')
  const mediumColumnIndex = planImportColumnDefs.findIndex(column => column.kind === 'businessMedium')
  if (!lists.length || typeColumnIndex < 0 || largeColumnIndex < 0 || mediumColumnIndex < 0) return ''
  const largeCellRef = `$${getExcelColumnName(typeColumnIndex + 1)}2`
  const mediumCellRef = `$${getExcelColumnName(largeColumnIndex + 1)}2`
  const buildValidation = (columnLetter, formula) => `<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorStyle="warning" sqref="${columnLetter}2:${columnLetter}${planImportValidationLastRow}"><formula1>${escapeXml(formula)}</formula1></dataValidation>`
  return buildValidation(getExcelColumnName(largeColumnIndex + 1), `INDIRECT(${largeCellRef})`) + buildValidation(getExcelColumnName(mediumColumnIndex + 1), `INDIRECT(${mediumCellRef})`)
}

// 生成级联列表隐藏工作表 XML：每列首行为命名区域名，下方为该区域的候选值。
export function createCascadeSheetXml(lists = []) {
  const maxRowCount = lists.reduce((max, list) => Math.max(max, list.labels.length + 1), 1)
  const rows = []
  for (let rowNumber = 1; rowNumber <= maxRowCount; rowNumber += 1) {
    const cells = lists
      .map((list, index) => ({ list, columnNumber: index + 1 }))
      .filter(({ list }) => rowNumber === 1 ? true : rowNumber <= list.labels.length + 1)
      .map(({ list, columnNumber }) => `<c r="${getExcelColumnName(columnNumber)}${rowNumber}"${rowNumber === 1 ? ' s="1"' : ''} t="inlineStr"><is><t xml:space="preserve">${escapeXml(rowNumber === 1 ? list.name : list.labels[rowNumber - 2])}</t></is></c>`)
    rows.push(`<row r="${rowNumber}"${rowNumber === 1 ? ` ht="${planImportHeaderRowHeight}" customHeight="1"` : ''}>${cells.join('')}</row>`)
  }
  const lastColumn = getExcelColumnName(Math.max(1, lists.length))
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:${lastColumn}${maxRowCount}"/><sheetData>${rows.join('')}</sheetData></worksheet>`
}

// 生成级联命名区域 XML，区域名与上级单元格文本一致，供裸 INDIRECT 引用。
export function createCascadeDefinedNamesXml(lists = []) {
  if (!lists.length) return ''
  const definitions = lists.map((list, index) => {
    const columnLetter = getExcelColumnName(index + 1)
    return `<definedName name="${list.name}">'${escapeXml(planImportCascadeSheetName)}'!$${columnLetter}$2:$${columnLetter}$${list.labels.length + 1}</definedName>`
  })
  return `<definedNames>${definitions.join('')}</definedNames>`
}

/*
 * 生成业务大类/业务中类的失配标红条件格式。
 * xlsx 无宏无法在门类切换时自动清除下级单元格，改用条件格式实时判定：
 * 当前值只要不完全落在所选上级的命名区域里（含“、”分隔多值时任一段命中即算有效），
 * 就以“差”样式标红，提示更换上级后重新选择；上级为空或公式引用失效时不标红。
 */
export function createInvalidCategoryFlagXml() {
  const largeColumnIndex = planImportColumnDefs.findIndex(column => column.kind === 'businessLarge')
  const mediumColumnIndex = planImportColumnDefs.findIndex(column => column.kind === 'businessMedium')
  const typeColumnIndex = planImportColumnDefs.findIndex(column => column.kind === 'businessType')
  if (largeColumnIndex < 0 || mediumColumnIndex < 0 || typeColumnIndex < 0) return ''
  const buildRule = (priority, parentRef, columnLetter) => `<conditionalFormatting sqref="${columnLetter}2:${columnLetter}${planImportValidationLastRow}"><cfRule type="expression" dxfId="${planImportFlagDxfIndex}" priority="${priority}"><formula>AND(${parentRef}&lt;&gt;"",${columnLetter}2&lt;&gt;"",SUMPRODUCT(--ISNUMBER(SEARCH(INDIRECT(${parentRef}),${columnLetter}2)))=0)</formula></cfRule></conditionalFormatting>`
  return buildRule(1, `$${getExcelColumnName(typeColumnIndex + 1)}2`, getExcelColumnName(largeColumnIndex + 1)) + buildRule(2, `$${getExcelColumnName(largeColumnIndex + 1)}2`, getExcelColumnName(mediumColumnIndex + 1))
}

// 生成数据表：仅一行表头，冻结首行并设置列宽。
function createDataSheetXml(allocations, extraValidations = '') {
  const headerRow = createHeaderRowXml(planImportColumnDefs.map(column => column.header))
  const cols = `<cols>${planImportColumnDefs.map((column, index) => `<col min="${index + 1}" max="${index + 1}" width="${column.width}" customWidth="1"/>`).join('')}</cols>`
  const lastColumn = getExcelColumnName(planImportColumnDefs.length)
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:${lastColumn}1"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="14"/>${cols}<sheetData>${headerRow}</sheetData>${createInvalidCategoryFlagXml()}${createDataValidationsXml(allocations, extraValidations)}</worksheet>`
}

// 生成隐藏选项表 XML：每列首行为字段名，下方为可选值。
export function createOptionsSheetXml(allocations) {
  const maxRowCount = allocations.reduce((max, allocation) => Math.max(max, allocation.labels.length + 1), 1)
  const rows = []
  for (let rowNumber = 1; rowNumber <= maxRowCount; rowNumber += 1) {
    const cells = allocations
      .filter(allocation => rowNumber === 1 ? true : rowNumber <= allocation.labels.length + 1)
      .map(allocation => `<c r="${getExcelColumnName(allocation.optionColumnNumber)}${rowNumber}"${rowNumber === 1 ? ' s="1"' : ''} t="inlineStr"><is><t xml:space="preserve">${escapeXml(rowNumber === 1 ? allocation.column.header : allocation.labels[rowNumber - 2])}</t></is></c>`)
    rows.push(`<row r="${rowNumber}"${rowNumber === 1 ? ` ht="${planImportHeaderRowHeight}" customHeight="1"` : ''}>${cells.join('')}</row>`)
  }
  const lastColumn = getExcelColumnName(Math.max(1, allocations.length))
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:${lastColumn}${maxRowCount}"/><sheetData>${rows.join('')}</sheetData></worksheet>`
}

// 生成填写说明工作表 XML，字段说明直接由列定义生成，保持与数据列同步。
export function createGuideSheetXml() {
  const guideLines = [
    '采购计划录入导入模版 · 填写说明',
    '使用流程',
    '1. 下载本模版，在“计划明细”工作表中填写计划明细（每行一条计划）。',
    '2. 在页面点击“导入模板”选择填好的文件，系统解析后回填计划列表。',
    '3. 核对无误后提交，系统为每条计划自动生成计划编号并归档。',
    '字段说明',
  ]
  const rows = guideLines.map((text, index) => `<row r="${index + 1}"><c r="A${index + 1}"${index === 0 ? ' s="1"' : ''} t="inlineStr"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c></row>`)
  const tableHeaderRowNumber = guideLines.length + 1
  const tableHeaderCells = ['序', '字段名（表头）', '必填', '格式与填写要求'].map((text, index) => `<c r="${getExcelColumnName(index + 1)}${tableHeaderRowNumber}" s="1" t="inlineStr"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`)
  rows.push(`<row r="${tableHeaderRowNumber}" ht="${planImportHeaderRowHeight}" customHeight="1">${tableHeaderCells}</row>`)
  planImportColumnDefs.forEach((column, index) => {
    const rowNumber = tableHeaderRowNumber + index + 1
    const cells = [String(index + 1), column.header, column.required || '选填', column.note || '']
      .map((text, columnIndex) => `<c r="${getExcelColumnName(columnIndex + 1)}${rowNumber}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`)
    rows.push(`<row r="${rowNumber}">${cells.join('')}</row>`)
  })
  const noteStartRowNumber = tableHeaderRowNumber + planImportColumnDefs.length + 2
  const notes = [
    '注意事项',
    '1. “计划明细”工作表的表头名称、列顺序请勿修改、删除或增列，否则导入时提示“Excel 表头不符合采购计划录入模板”。',
    '2. 业务类型按门类名称匹配；业务大类、业务中类的下拉随上级选择联动，须与所选业务类型、业务大类逐级对应，匹配不到时该字段留空并按行号提示；更换上级后请重新选择下级。',
    '3. 每次导入最多 1000 条计划；空行会被忽略；提示按 Excel 实际行号定位。',
    '4. 计划编号无需填写：提交后由系统自动生成。',
    '5. 部门编码可参考“部门编码参考”工作表；经办部门、对口集团条线部门支持填写名称或编码。',
    '6. 业务分类目录可参考“分类目录参考”工作表，按其中的门类、大类、中类名称填写。',
  ]
  notes.forEach((text, index) => {
    const rowNumber = noteStartRowNumber + index
    rows.push(`<row r="${rowNumber}"><c r="A${rowNumber}"${index === 0 ? ' s="1"' : ''} t="inlineStr"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c></row>`)
  })
  const cols = '<cols><col min="1" max="1" width="8" customWidth="1"/><col min="2" max="2" width="26" customWidth="1"/><col min="3" max="3" width="10" customWidth="1"/><col min="4" max="4" width="60" customWidth="1"/></cols>'
  const lastRowNumber = noteStartRowNumber + notes.length - 1
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:D${lastRowNumber}"/>${cols}<sheetData>${rows.join('')}</sheetData></worksheet>`
}

// 生成部门编码参考工作表 XML，公司名称按部门顺序变化时逐组展示一次。
export function createDepartmentSheetXml(departments = []) {
  const rows = [`<row r="1" ht="${planImportHeaderRowHeight}" customHeight="1">${['公司名称', '部门编码', '部门名称'].map((text, index) => `<c r="${getExcelColumnName(index + 1)}1" s="1" t="inlineStr"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`).join('')}</row>`]
  let lastCompanyName = ''
  departments.forEach((department, index) => {
    const companyName = department.parentName || ''
    const displayCompanyName = companyName !== lastCompanyName ? companyName : ''
    lastCompanyName = companyName
    const rowNumber = index + 2
    const cells = [displayCompanyName, department.orgCode || '', department.orgText || department.orgName || '']
      .map((text, columnIndex) => `<c r="${getExcelColumnName(columnIndex + 1)}${rowNumber}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`)
    rows.push(`<row r="${rowNumber}">${cells.join('')}</row>`)
  })
  const cols = '<cols><col min="1" max="1" width="24" customWidth="1"/><col min="2" max="2" width="14" customWidth="1"/><col min="3" max="3" width="22" customWidth="1"/></cols>'
  const lastRowNumber = Math.max(1, departments.length + 1)
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:C${lastRowNumber}"/>${cols}<sheetData>${rows.join('')}</sheetData></worksheet>`
}

// 按层级深度生成分类类型名称，节点自带 type 时优先使用。
function getCategoryNodeType(node, depth) {
  if (node?.type) return node.type
  return ['业务门类', '业务大类', '业务中类', '业务小类'][depth - 1] || ''
}

// 生成分类目录参考工作表 XML，按门类/大类/中类/小类逐行列出编码与完整路径；
// 名称列在同一节点覆盖的后代行范围内做纵向合并，锚点保留名称并纵向居中。
export function createCategorySheetXml(referenceTree = []) {
  const rows = [`<row r="1" ht="${planImportHeaderRowHeight}" customHeight="1">${['门类', '大类', '中类', '小类', '类型', '编码', '完整路径'].map((text, index) => `<c r="${getExcelColumnName(index + 1)}1" s="1" t="inlineStr"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`).join('')}</row>`]
  const mergeCells = []
  const collectRows = (nodes, ancestors) => {
    (nodes || []).forEach(node => {
      if (!node || node.value === undefined) return
      const names = [...ancestors.names, String(node.label ?? node.value)]
      const depth = names.length
      const rowNumber = rows.length + 1
      const children = depth < 4 ? (node.children || []).filter(child => child && child.value !== undefined) : []
      const coveredColumns = ancestors.coveredColumns || []
      const cells = []
      for (let level = 1; level <= 4; level += 1) {
        if (level === depth) {
          // 本级锚点单元格：保留名称，有后代行时纵向合并并居中。
          const style = children.length ? ` s="${planImportCenterStyleIndex}"` : ''
          cells.push(`<c r="${getExcelColumnName(level)}${rowNumber}"${style} t="inlineStr"><is><t xml:space="preserve">${escapeXml(names[depth - 1])}</t></is></c>`)
        } else if (coveredColumns.includes(level)) {
          // 处于祖先节点的合并范围内，仅保留锚点单元格。
          continue
        } else {
          cells.push(`<c r="${getExcelColumnName(level)}${rowNumber}" t="inlineStr"><is><t xml:space="preserve"></t></is></c>`)
        }
      }
      ;[getCategoryNodeType(node, depth), String(node.value), names.join(' / ')].forEach((text, index) => {
        cells.push(`<c r="${getExcelColumnName(index + 5)}${rowNumber}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`)
      })
      rows.push(`<row r="${rowNumber}">${cells.join('')}</row>`)
      if (children.length) {
        const startRowNumber = rowNumber
        collectRows(children, { names, coveredColumns: [...coveredColumns, depth] })
        mergeCells.push(`<mergeCell ref="${getExcelColumnName(depth)}${startRowNumber}:${getExcelColumnName(depth)}${rows.length}"/>`)
      }
    })
  }
  collectRows(referenceTree, { names: [] })
  const cols = '<cols><col min="1" max="4" width="20" customWidth="1"/><col min="5" max="5" width="10" customWidth="1"/><col min="6" max="6" width="30" customWidth="1"/><col min="7" max="7" width="50" customWidth="1"/></cols>'
  const lastRowNumber = Math.max(1, rows.length)
  const mergeCellsXml = mergeCells.length ? `<mergeCells count="${mergeCells.length}">${mergeCells.join('')}</mergeCells>` : ''
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:G${lastRowNumber}"/>${cols}<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetData>${rows.join('')}</sheetData>${mergeCellsXml}</worksheet>`
}

// 表头样式：加粗、底色填充并垂直居中；附失配标红条件格式的差异样式。
export function createStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="宋体"/></font><font><b/><sz val="11"/><name val="宋体"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="${planImportHeaderFill}"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" horizontal="center" wrapText="1"/></alignment></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center"/></alignment></xf></cellXfs><cellStyles count="1"><cellStyle name="常规" xfId="0" builtinId="0"/></cellStyles><dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/></styleSheet>`
}

/*
 * 生成采购计划导入模板 Blob。
 * config：{ lists, departments, businessTypes, lineDepartments, businessCategoryReference, historyResultNames }
 * 数据表仅含表头（加粗加高加底色），附填写说明、部门编码参考、分类目录参考三个副表，
 * 下拉选项集中存放在隐藏的“选项”表，业务大类/业务中类的级联选项存放在隐藏的“级联目录”表。
 */
export async function createPlanImportTemplateBlob(config = {}) {
  const { default: JSZip } = await import('jszip')
  const normalizedConfig = {
    lists: config.lists || {},
    departments: config.departments || [],
    businessTypes: config.businessTypes || [],
    lineDepartments: config.lineDepartments || [],
    businessCategoryReference: config.businessCategoryReference || [],
    historyResultNames: config.historyResultNames || [],
  }
  const allocations = allocateOptionColumns(normalizedConfig)
  const cascadeLists = buildBusinessCascadeLists(normalizedConfig)
  const cascadeValidationsXml = createCascadeValidationsXml(normalizedConfig, allocations, cascadeLists)
  const sheets = [
    { name: planImportSheetName, xml: createDataSheetXml(allocations, cascadeValidationsXml) },
    { name: planImportGuideSheetName, xml: createGuideSheetXml() },
    { name: planImportDepartmentSheetName, xml: createDepartmentSheetXml(normalizedConfig.departments) },
    { name: planImportCategorySheetName, xml: createCategorySheetXml(config.businessCategoryReference || normalizedConfig.businessTypes) },
    { name: planImportOptionsSheetName, xml: createOptionsSheetXml(allocations), hidden: true },
    ...(cascadeLists.length ? [{ name: planImportCascadeSheetName, xml: createCascadeSheetXml(cascadeLists), hidden: true }] : []),
  ]

  const contentTypesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + sheets.map((_, index) => `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') + '</Types>'
  const rootRelationshipsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheets.map((sheet, index) => `<sheet name="${escapeXml(sheet.name)}" sheetId="${index + 1}"${sheet.hidden ? ' state="hidden"' : ''} r:id="rId${index + 1}"/>`).join('')}</sheets>${createCascadeDefinedNamesXml(cascadeLists)}</workbook>`
  const workbookRelationshipsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + sheets.map((_, index) => `<Relationship Id="rId${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`).join('') + `<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`

  const zip = new JSZip()
  zip.file('[Content_Types].xml', contentTypesXml)
  zip.file('_rels/.rels', rootRelationshipsXml)
  zip.file('xl/workbook.xml', workbookXml)
  zip.file('xl/_rels/workbook.xml.rels', workbookRelationshipsXml)
  zip.file('xl/styles.xml', createStylesXml())
  sheets.forEach((sheet, index) => zip.file(`xl/worksheets/sheet${index + 1}.xml`, sheet.xml))
  return zip.generateAsync({ type: 'blob', mimeType: xlsxMimeType })
}
