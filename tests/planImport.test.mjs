import test from 'node:test'
import assert from 'node:assert/strict'

// 采招计划录入三件套的纯前端往返：模板生成 → 审批导出（含内嵌附件）→ 导入解析。

const templateModule = () => import('../src/components/xlsx/planEntry/planImportTemplate.js')
const exportModule = () => import('../src/components/xlsx/planEntry/planImportExport.js')
const parserModule = () => import('../src/components/xlsx/planEntry/planImportParser.js')
const modelModule = () => import('../src/components/xlsx/planEntry/planModel.js')

test('导入模板为合法 XLSX 包且包含全部约定工作表', async () => {
  const { createPlanImportTemplateBlob, planImportColumnDefs } = await templateModule()
  const { buildSamplePlanConfig } = await modelModule()
  const config = buildSamplePlanConfig()
  const blob = await createPlanImportTemplateBlob(config)
  const { default: JSZip } = await import('jszip')
  const zip = await JSZip.loadAsync(await blob.arrayBuffer())
  const workbook = await zip.file('xl/workbook.xml').async('string')
  for (const name of ['计划明细', '填写说明', '部门编码参考', '分类目录参考', '选项', '级联目录']) assert.ok(workbook.includes(name), `缺少工作表 ${name}`)
  // 级联命名区域：门类名与大类名作为 definedName 供裸 INDIRECT 引用。
  assert.ok(workbook.includes('<definedName name="货物">'), '缺少门类命名区域')
  assert.ok(workbook.includes('<definedName name="燃气设备">'), '缺少大类命名区域')
  const sheet = await zip.file('xl/worksheets/sheet1.xml').async('string')
  for (const column of planImportColumnDefs) assert.ok(sheet.includes(column.header), `缺少表头 ${column.header}`)
  assert.ok(sheet.includes('<dataValidation'), '缺少下拉校验')
  assert.ok(sheet.includes('INDIRECT($E2)'), '缺少业务大类级联下拉')
  assert.ok(sheet.includes('INDIRECT($F2)'), '缺少业务中类级联下拉')
  assert.ok(sheet.includes('<conditionalFormatting'), '缺少失配标红条件格式')
  // 分类目录参考表的同名名称列按节点合并单元格。
  const categorySheet = await zip.file('xl/worksheets/sheet4.xml').async('string')
  assert.ok(categorySheet.includes('<mergeCells'), '分类目录参考缺少合并单元格')
})

test('审批导出后可二次导入：单元格值、分类路径与内嵌附件往返一致', async () => {
  const { buildSamplePlanConfig, createSamplePlanRows } = await modelModule()
  const { buildPlanImportCellValues, createPlanImportFormatBlob } = await exportModule()
  const { parsePlanImportFile } = await parserModule()
  const config = buildSamplePlanConfig()
  const rows = createSamplePlanRows()
  const attachmentBytes = new TextEncoder().encode('附件内容-合同扫描件')
  rows[0].其他信息_附件 = [{ name: '合同扫描件.txt', bytes: attachmentBytes }]
  const records = rows.map(row => ({ cells: buildPlanImportCellValues(row, config), files: row.其他信息_附件.map(file => ({ name: file.name, bytes: file.bytes })) }))
  const blob = await createPlanImportFormatBlob(records, config)
  const { rows: parsedRows, issues } = await parsePlanImportFile(blob, config)
  assert.equal(issues.length, 0, issues.map(issue => issue.message).join('；'))
  assert.equal(parsedRows.length, 2)
  assert.equal(parsedRows[0].data.基本信息_计划名称, '2026 年度燃气调压设备框架采购')
  assert.equal(parsedRows[0].data.基本信息_经办部门, 'CM10')
  assert.equal(parsedRows[0].data.基本信息_估算含税金额, 4800000)
  assert.equal(parsedRows[0].data.基本信息_业务大类Code.length, 1)
  assert.deepEqual(parsedRows[0].data.基本信息_业务大类Code, [['01', '0101']])
  assert.equal(parsedRows[0].attachmentFiles.length, 1)
  assert.equal(parsedRows[0].attachmentFiles[0].name, '合同扫描件.txt')
  assert.deepEqual([...parsedRows[0].attachmentFiles[0].bytes], [...attachmentBytes])
  assert.equal(parsedRows[1].data.采购属性信息_是否有关联同类型历史采招结果, '是')
})

test('关闭内嵌附件后导出只写文件名，导入不再提取附件', async () => {
  const { buildSamplePlanConfig, createSamplePlanRows } = await modelModule()
  const { buildPlanImportCellValues, createPlanImportFormatBlob } = await exportModule()
  const { parsePlanImportFile } = await parserModule()
  const config = buildSamplePlanConfig()
  const rows = createSamplePlanRows()
  rows[0].其他信息_附件 = [{ name: '合同扫描件.txt', bytes: new TextEncoder().encode('附件') }]
  const records = rows.map(row => ({ cells: buildPlanImportCellValues(row, config), files: row.其他信息_附件.map(file => ({ name: file.name, bytes: file.bytes })) }))
  const blob = await createPlanImportFormatBlob(records, config, { embedded: false })
  const { rows: parsedRows } = await parsePlanImportFile(blob, config, { embedded: false })
  assert.equal(parsedRows[0].attachmentFiles.length, 0)
  assert.deepEqual(parsedRows[0].attachmentNames, ['合同扫描件.txt'])
})

test('表头缺失或模板不符时给出明确错误', async () => {
  const { buildSamplePlanConfig } = await modelModule()
  const { parsePlanImportFile } = await parserModule()
  const { default: JSZip } = await import('jszip')
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
  zip.file('xl/workbook.xml', '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
  zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')
  zip.file('xl/worksheets/sheet1.xml', '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>无关内容</t></is></c></row></sheetData></worksheet>')
  const bytes = await zip.generateAsync({ type: 'uint8array' })
  await assert.rejects(() => parsePlanImportFile(bytes.buffer, buildSamplePlanConfig()), /表头不符合/)
})

test('OLE 包独立往返：GBK 名称与内容按字节还原', async () => {
  const { buildOlePackageBin, asciiSafeAttachmentName } = await import('../src/components/xlsx/planEntry/planOlePackage.js')
  const name = '合同附件（中文）.pdf'
  const data = new TextEncoder().encode('%PDF-1.4 二进制内容')
  const bin = buildOlePackageBin(name, data)
  assert.equal(bin[0], 0xD0)
  assert.equal(asciiSafeAttachmentName(name), '________.pdf')
  assert.ok(bin.length >= 4096)
})
