import test from 'node:test'
import assert from 'node:assert/strict'

// 这些用例验证外部配置输入，不依赖 Vue 组件内部实现。
const settingsModule = () => import('../src/components/controlPanel/featureSettings.js')

test('配置实例独立，新增输出能力默认关闭', async () => {
  const { createSettings } = await settingsModule()
  const first = createSettings(), second = createSettings()
  first.settings.docx.editing = false
  assert.equal(second.settings.docx.editing, true)
  for (const key of ['convertPdf', 'barcode', 'watermark', 'batchPdf']) assert.equal(second.settings.docx[key], false)
})

test('配置 JSON 往返包含工作区和子开关，不包含文档数据', async () => {
  const { createSettings, serializeSettings, parseSettings } = await settingsModule()
  const state = createSettings()
  state.activeWorkspace = 'xlsx'
  state.settings.docx.generatorHeader = false
  assert.deepEqual(parseSettings(serializeSettings(state)), state)
  assert.equal(serializeSettings({ ...state, document: '不应保存' }).includes('不应保存'), false)
})

test('未知配置字段、非布尔开关、错误版本和错误工作区拒绝导入', async () => {
  const { createSettings, parseSettings } = await settingsModule()
  const state = createSettings()
  for (const mutate of [value => { value.version = 9 }, value => { value.settings.docx.unknown = true }, value => { value.settings.docx.editing = 'false' }, value => { value.activeWorkspace = 'other' }]) {
    const input = structuredClone(state)
    mutate(input)
    assert.throws(() => parseSettings(JSON.stringify(input)))
  }
})

test('唯一功能清单覆盖全部默认开关且无重复', async () => {
  const { featureGroups, createSettings } = await settingsModule()
  const { settings } = createSettings()
  for (const workspace of ['docx', 'xlsx', 'pdf']) {
    const keys = featureGroups[workspace].flatMap(group => group.items.map(item => item.key))
    assert.equal(new Set(keys).size, keys.length)
    assert.deepEqual([...keys, 'enabled'].sort(), Object.keys(settings[workspace]).sort())
  }
})

test('子功能不能绕过对应表格、样式和工作表能力', async () => {
  const { createSettings, isFeatureEnabled } = await settingsModule()
  const { settings } = createSettings()
  for (const [workspace, parent, child] of [
    ['docx', 'generatorTables', 'generatorMergedCells'],
    ['docx', 'scheduleHeader', 'scheduleHeaderImage'],
    ['docx', 'scheduleTables', 'scheduleWeekendMerge'],
    ['xlsx', 'styledStyles', 'styledBold'],
    ['xlsx', 'sampleMultiSheet', 'sampleFormulas'],
  ]) {
    settings[workspace][parent] = false
    assert.equal(isFeatureEnabled(workspace, settings[workspace], child), false, child)
    assert.equal(settings[workspace][child], true)
    settings[workspace][parent] = true
    assert.equal(isFeatureEnabled(workspace, settings[workspace], child), true)
  }
})

test('新增合同与采招功能受父级级联控制且默认值正确', async () => {
  const { createSettings, isFeatureEnabled } = await settingsModule()
  const { settings } = createSettings()
  for (const [workspace, parent, child] of [
    ['docx', 'contractTemplate', 'contractVersions'],
    ['docx', 'signingArea', 'signingDraw'],
    ['docx', 'signingArea', 'signingTransfer'],
    ['xlsx', 'planEntry', 'planImport'],
    ['xlsx', 'planEntry', 'planExport'],
    ['xlsx', 'planEntry', 'planEmbeddedAttachments'],
  ]) {
    settings[workspace][parent] = false
    assert.equal(isFeatureEnabled(workspace, settings[workspace], child), false, child)
    settings[workspace][parent] = true
    assert.equal(isFeatureEnabled(workspace, settings[workspace], child), true, child)
  }
  for (const key of ['contractTemplate', 'signingArea', 'signingDraw', 'signingMove', 'signingClear', 'signingTransfer', 'signingLocate', 'contractVersions']) assert.equal(settings.docx[key], true, key)
  assert.equal(settings.docx.contractStripRed, false)
  for (const key of ['planEntry', 'planTemplateDownload', 'planImport', 'planEmbeddedAttachments', 'planSampleRows', 'planExport']) assert.equal(settings.xlsx[key], true, key)
})

test('功能扩展开关默认开启并受父级控制', async () => {
  const { createSettings, isFeatureEnabled } = await settingsModule()
  const { settings } = createSettings()
  for (const key of ['contractExampleTemplate', 'signingText', 'signingSealTypes']) assert.equal(settings.docx[key], true, key)
  for (const key of ['planEdit', 'planFilter']) assert.equal(settings.xlsx[key], true, key)
  assert.equal(settings.pdf.valueTransfer, true)
  settings.docx.signingArea = false
  assert.equal(isFeatureEnabled('docx', settings.docx, 'signingText'), false)
  settings.xlsx.planEntry = false
  assert.equal(isFeatureEnabled('xlsx', settings.xlsx, 'planEdit'), false)
})
