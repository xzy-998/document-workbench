import test from 'node:test'
import assert from 'node:assert/strict'

// 合同模板库模型的纯函数部分：字段表格解析、区域字段同步与红字颜色判定。

const modelModule = () => import('../src/components/docx/contractTemplate/contractTemplateModel.js')

test('字段表格解析：首行约定、核心条款锁定与重复字段拒绝', async () => {
  const { parseTemplateRows } = await modelModule()
  const fields = parseTemplateRows([
    ['字段', '默认值', '区域类型'],
    ['合同编号', 'HT-2026-001', '普通'],
    ['违约责任', '按法律执行', '核心条款'],
  ])
  assert.deepEqual(fields, [
    { prop: '合同编号', value: 'HT-2026-001', locked: false },
    { prop: '违约责任', value: '按法律执行', locked: true },
  ])
  assert.throws(() => parseTemplateRows([['列一', '列二', '列三']]), /首行须为/)
  assert.throws(() => parseTemplateRows([['字段', '默认值', '区域类型'], ['重复', '', '普通'], ['重复', '', '普通']]), /不能重复/)
  assert.throws(() => parseTemplateRows([['字段', '默认值', '区域类型']]), /没有可读取的字段/)
})

test('区域字段同步：带 prop 的区域成为字段，值与锁定状态一致', async () => {
  const { syncTemplateRegionFields } = await modelModule()
  const { regions, fields, regionFields, editable } = syncTemplateRegionFields([
    { id: 'r1', page: 0, x: 0.1, y: 0.2, width: 0.3, height: 0.05, name: '甲方签名', prop: '甲方签名', value: '上海燃气', disabled: true },
    { id: 'r2', page: 1, x: 0.1, y: 0.3, width: 0.2, height: 0.04, name: '区域 2' },
  ])
  assert.equal(regions.length, 2)
  assert.deepEqual(fields, [{ prop: '甲方签名', value: '上海燃气', locked: true }])
  assert.equal(regionFields.length, 2)
  assert.equal(regionFields[1].label, '区域 2')
  assert.deepEqual(editable, [])
})

test('变量回填只覆盖允许字段，未知字段与嵌套路径安全处理', async () => {
  const { applyTemplateFields } = await modelModule()
  const target = { 合同编号: '旧值', 甲方: { 名称: '旧公司' }, 备注: '保留' }
  applyTemplateFields(target, [
    { prop: '合同编号', value: '新值' },
    { prop: '甲方.名称', value: '新公司' },
    { prop: '未知字段', value: '忽略' },
  ], ['合同编号', '甲方.名称'])
  assert.equal(target.合同编号, '新值')
  assert.equal(target.甲方.名称, '新公司')
  assert.equal(target.备注, '保留')
  assert.ok(!('未知字段' in target))
})

test('红字颜色判定：正红与深红命中，橙色、紫色与灰色放行', async () => {
  const { isRedFontColor } = await modelModule()
  for (const color of ['FF0000', 'C00000', 'DC143C', 'red']) assert.equal(isRedFontColor(color), true, color)
  for (const color of ['FFA500', '800080', '808080', '0000FF', '008000']) assert.equal(isRedFontColor(color), false, color)
})

test('签署区域写入 DOCX 后区域元数据可回读且保留签署属性', async () => {
  const { embedTemplateRegions } = await modelModule()
  const { readRegionsFromDocx } = await import('../src/shared/regions.js')
  const { default: JSZip } = await import('jszip')
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
  zip.file('word/document.xml', '<?xml version="1.0"?><document xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><body><p><r><t>合同正文</t></r></p></body></document>')
  const source = new File([await zip.generateAsync({ type: 'blob' })], '合同.docx', { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' })
  const regions = [{ id: 'r1', page: 0, x: 0.5, y: 0.8, width: 0.3, height: 0.05, name: '甲方签名', role: '甲方', signType: 'signature', prop: '甲方签名', value: '上海燃气', disabled: true }]
  const output = await embedTemplateRegions(source, regions, '合同-签署版.docx')
  assert.equal(output.name, '合同-签署版.docx')
  const restored = await readRegionsFromDocx(output)
  assert.equal(restored.length, 1)
  assert.equal(restored[0].prop, '甲方签名')
  assert.equal(restored[0].role, '甲方')
  assert.equal(restored[0].signType, 'signature')
  assert.equal(restored[0].value, '上海燃气')
})
