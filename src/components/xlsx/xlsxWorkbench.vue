<template>
  <div v-show="settings.enabled">
    <!-- 工作簿文件操作与工作表切换区。 -->
    <section class="section-card">
      <div class="action-bar">
        <fileImport
          v-if="settings.importFile"
          extension=".xlsx"
          label="导入 XLSX"
          :loading="busy"
          @selected="importFile"
        /><el-button v-if="settings.sample" @click="generatorVisible = !generatorVisible"
          >{{ generatorVisible ? '收起' : '展开' }}示例生成</el-button
        ><el-button v-if="settings.tableExamples" @click="toggleTableExamples">原表格导出示例</el-button>
        <el-button v-if="settings.planEntry" @click="togglePlanEntry">采招计划录入</el-button>
        <el-button v-if="settings.fileService" @click="toggleTransfer">文件服务示例</el-button>
        <xlsxExport
          v-if="settings.exportFile && workbook"
          :workbook="workbook"
          :regions="regions"
          :file-name="fileName"
          :settings="settings"
        /><span class="inline-status">{{ fileName }}</span
        ><el-select
          v-if="settings.multiSheet && workbook"
          v-model="sheetName"
          aria-label="工作表"
          style="width: 160px"
          @change="changeSheet"
          ><el-option v-for="name in workbook.SheetNames" :key="name" :value="name"
        /></el-select>
      </div>
    </section>
    <!-- 工作簿历史、定位和范围剪贴板，全部由面板开关控制。 -->
    <section v-if="workbook" class="section-card">
      <div class="action-bar">
        <template v-if="settings.history"><el-button :disabled="!canUndo || !settings.editing" @click="restoreHistory('undo')">撤销</el-button><el-button :disabled="!canRedo || !settings.editing" @click="restoreHistory('redo')">重做</el-button></template>
        <template v-if="settings.locateCell"><el-input v-model="locationAddress" style="width: 110px" aria-label="定位单元格地址" placeholder="例如 B2" @keyup.enter="locateCell" /><el-button @click="locateCell">定位单元格</el-button></template>
        <template v-if="settings.clipboard"><el-button :disabled="!selection" @click="copySelection">复制选区</el-button><el-button :disabled="!selection || !settings.editing" @click="pasteSelection(clipboardText)">粘贴到选区</el-button></template>
      </div>
      <el-input v-if="settings.clipboard" v-model="clipboardText" type="textarea" :rows="2" aria-label="范围粘贴内容" placeholder="在此粘贴以制表符分列的内容，或直接在单元格按 Ctrl+V" />
    </section>
    <xlsxGenerator :settings="settings"
      v-show="settings.sample && generatorVisible"
      @generated="setWorkbook($event, '合同工作簿.xlsx')"
    />
    <!-- 原表格数据、基础导出与样式导出的组合示例区。 -->
    <tableExamples v-if="tableExamplesVisited" v-show="tableExamplesVisible && settings.tableExamples" :settings="settings" @generated="setWorkbook($event, $event.name)" />
    <planEntry v-if="planEntryVisited" v-show="planEntryVisible && settings.planEntry" :settings="settings" @exported="importFile($event, '采招计划录入.xlsx')" />
    <fileTransfer v-if="transferVisited" v-show="transferVisible && settings.fileService" format="xlsx" :settings="settings" :has-file="Boolean(workbook)" :get-file="getTransferFile" @received="importFile($event.file, $event.name)" />
    <template v-if="workbook"
      ><xlsxRegionMarker
        v-if="settings.marking"
        :regions="regions"
        @update:regions="updateRegions"
        :sheet-name="sheetName"
        :settings="settings"
        :sheet-names="workbook.SheetNames"
        :selection="selection"
        :row-count="view.rows.length"
        :column-count="view.columns.length"
        :clear-enabled="settings.clearRegions" /><xlsxEditor
        v-if="editorVisited"
        v-show="settings.editing"
        :view="view"
        :sheet-name="sheetName"
        :regions="regions"
        :originals="originals[sheetName] || {}"
        :lock-original="settings.lockOriginal"
        :formatting="settings.formatting"
        :add-rows="settings.addRows"
        :remove-rows="settings.removeRows"
        :editing="settings.editing"
        :clipboard="settings.clipboard"
        :selection="selection"
        @select="selection = $event"
        @edit="editCell"
        @format="formatCell"
        @add-row="addRow"
        @remove-row="removeRow"
        @paste="pasteSelection($event)"
        @history="restoreHistory($event)" /><xlsxPreview v-if="settings.preview" :view="view" :pagination="settings.previewPagination" :sheet-name="sheetName"
    /></template>
    <el-empty v-else description="导入 XLSX 或生成示例工作簿" />
  </div>
</template>
<script setup>
import { computed, defineAsyncComponent, markRaw, ref, watch } from 'vue'
import { ElMessage } from 'element-plus'
import { createEditHistory } from '../../shared/editHistory.js'
import { getSheetView, isCellInRegion, parseCellRange, readWorkbook, updateCell, exportWorkbook, applyCellGrid } from './sheetModel.js'
import { isFeatureEnabled } from '../controlPanel/featureSettings.js'
import { createXlsxOptions } from './workbenchOptions.js'
const fileImport = defineAsyncComponent(() => import('../fileImport/fileImport.vue'))
const xlsxGenerator = defineAsyncComponent(() => import('./generator/xlsxGenerator.vue'))
const xlsxRegionMarker = defineAsyncComponent(() => import('./regionMarker/xlsxRegionMarker.vue'))
const xlsxEditor = defineAsyncComponent(() => import('./editor/xlsxEditor.vue'))
const xlsxPreview = defineAsyncComponent(() => import('./preview/xlsxPreview.vue'))
const xlsxExport = defineAsyncComponent(() => import('./export/xlsxExport.vue'))
const tableExamples = defineAsyncComponent(() => import('./tableExamples/tableExamples.vue'))
const planEntry = defineAsyncComponent(() => import('./planEntry/planEntry.vue'))
const fileTransfer = defineAsyncComponent(() => import('../fileTransfer/fileTransfer.vue'))
const props = defineProps({
  settings: { type: Object, default: () => ({}) },
  sourceFile: Blob,
  sourceName: { type: String, default: '合同工作簿.xlsx' },
})
const emit = defineEmits(['workbook-change'])
/** 合并调用方的部分配置，未传入时保留标准工作簿能力。 */
const settings = computed(() => { const options = { ...createXlsxOptions(), ...props.settings }; return Object.fromEntries(Object.keys(options).map(key => [key, isFeatureEnabled('xlsx', options, key)])) })
const workbook = ref(null),
  sheetName = ref(''),
  fileName = ref(''),
  regions = ref([]),
  originals = ref({}),
  view = ref({ rows: [], columns: [], merges: [] }),
  selection = ref(null),
  busy = ref(false),
  generatorVisible = ref(true),
  tableExamplesVisible = ref(false),
  tableExamplesVisited = ref(false),
  planEntryVisible = ref(false),
  planEntryVisited = ref(false),
  transferVisible = ref(false),
  transferVisited = ref(false)
const locationAddress = ref('B2'), clipboardText = ref(''), editorVisited = ref(settings.value.editing), historyVersion = ref(0)
const history = createEditHistory(null, 20)
/** 将当前工作簿与权限作为一个完整快照，不跨文件共享历史。 */
const getSnapshot = () => ({ workbook: workbook.value, regions: regions.value, originals: originals.value, sheetName: sheetName.value })
/** 用户更新权限后以当前数据重建历史，禁止旧快照移除新禁用范围。 */
const updateRegions = (value) => { if (!settings.value.marking) return; regions.value = value; history.reset(getSnapshot()); historyVersion.value++ }
/** 只在历史功能开启时记录当前编辑结果。 */
const recordHistory = () => { if (settings.value.history) history.push(getSnapshot()); historyVersion.value++ }
/** 读取当前历史记录能否撤销。 */
const canUndo = computed(() => { historyVersion.value; return history.canUndo })
/** 读取当前历史记录能否重做。 */
const canRedo = computed(() => { historyVersion.value; return history.canRedo })
/** 恢复工作簿、保护状态和权限坐标，关闭编辑时拒绝执行。 */
const restoreHistory = async (action) => {
  if (!settings.value.history || !settings.value.editing || busy.value) return
  const snapshot = history[action]()
  if (!snapshot) return
  workbook.value = markRaw(snapshot.workbook); regions.value = snapshot.regions; originals.value = snapshot.originals; sheetName.value = snapshot.sheetName
  historyVersion.value++; await refreshView()
}
/** 根据明确地址选择并定位当前工作表的实际单元格。 */
const locateCell = async () => {
  try {
    if (!settings.value.locateCell) return
    const range = await parseCellRange(locationAddress.value.trim(), locationAddress.value.trim())
    if (range.s.r >= view.value.rows.length || range.s.c >= view.value.columns.length) throw new Error('地址超出当前工作表')
    const address = locationAddress.value.trim().toUpperCase(); selection.value = { start: address, end: address }
  } catch (error) { ElMessage.warning(error.message) }
}
/** 将明确选区转换为 TSV，保留文字中的制表符、引号与换行。 */
const copySelection = async () => {
  if (!settings.value.clipboard || !selection.value) return
  try {
    const range = await parseCellRange(selection.value.start, selection.value.end), rows = []
    for (let row = range.s.r; row <= range.e.r; row++) {
      const values = []
      for (let column = range.s.c; column <= range.e.c; column++) { const value = String(view.value.rows[row]?.[column]?.value ?? ''); values.push(/[\t\r\n"]/.test(value) ? '"' + value.replaceAll('"', '""') + '"' : value) }
      rows.push(values.join('\t'))
    }
    clipboardText.value = rows.join('\n'); await navigator.clipboard.writeText(clipboardText.value)
    ElMessage.success('选区内容已复制')
  } catch (error) { ElMessage.error(`复制失败：${error.message}`) }
}
/** 粘贴前校验完整范围，任何受保护单元格都使整次操作不写入。 */
const pasteSelection = async (text) => {
  if (!settings.value.editing || !settings.value.clipboard || !selection.value || busy.value) return
  const version = fileVersion, name = sheetName.value, start = selection.value.start
  try {
    // 先让异步依赖就绪，再核对文档与开关，避免旧工作表任务写入新文件。
    await parseCellRange(start, start)
    if (version !== fileVersion || name !== sheetName.value || !settings.value.editing || !settings.value.clipboard) return
    await applyCellGrid(workbook.value, name, start, text, { originals: originals.value[name], regions: regions.value, lockOriginal: settings.value.lockOriginal })
    recordHistory(); await refreshView()
  } catch (error) { ElMessage.warning(error.message) }
}
/** 编辑器首次开启后保留实例与分页，关闭历史功能时重置过期记录。 */
watch(() => [settings.value.editing, settings.value.history, settings.value.lockOriginal], () => { if (settings.value.editing) editorVisited.value = true; history.reset(getSnapshot()); historyVersion.value++ })
/** 首次打开才加载原表格示例，收起后继续保留编辑数据。 */
const toggleTableExamples = () => { tableExamplesVisited.value = true; tableExamplesVisible.value = !tableExamplesVisible.value }
/** 首次打开才加载采招计划录入，收起后保留已导入的计划记录。 */
const togglePlanEntry = () => { planEntryVisited.value = true; planEntryVisible.value = !planEntryVisible.value }
/** 首次打开才加载文件服务组件，服务请求由用户操作触发。 */
const toggleTransfer = () => { transferVisited.value = true; transferVisible.value = !transferVisible.value }
/** 上传最新工作簿及区域配置，保留所有工作表和已有样式。 */
const getTransferFile = async () => {
  if (!workbook.value) throw new Error('当前没有 XLSX 工作簿')
  const version = fileVersion, name = fileName.value, file = await exportWorkbook(workbook.value, regions.value)
  if (version !== fileVersion) throw new Error('工作簿已更换，请重新上传')
  return { file, name }
}
let viewVersion = 0,
  fileVersion = 0
/** 读取当前工作表的展示数据，避免过期工作表结果覆盖当前选择。 */
const refreshView = async () => {
  const version = ++viewVersion
  if (!workbook.value || !sheetName.value) return
  const result = await getSheetView(workbook.value.Sheets[sheetName.value])
  if (version === viewVersion) view.value = result
}
/** 载入工作簿并记录原有内容，只由当前工作区保存模板原文保护状态。 */
const setWorkbook = async (result, name) => {
  const version = ++fileVersion
  workbook.value = markRaw(result.workbook)
  regions.value = result.regions
  fileName.value = name
  originals.value = {}
  selection.value = null
  result.workbook.SheetNames.forEach((name) => {
    originals.value[name] = {}
    Object.entries(result.workbook.Sheets[name]).forEach(([address, cell]) => {
      if (!address.startsWith('!') && (cell.f || (cell.v !== undefined && cell.v !== '')))
        originals.value[name][address] = true
    })
  })
  sheetName.value = result.workbook.SheetNames[0] || ''
  generatorVisible.value = false
  history.reset(getSnapshot()); historyVersion.value++
  await refreshView()
  if (version !== fileVersion) return
  busy.value = false
  emit('workbook-change', { workbook: result.workbook, regions: regions.value, name })
}
/** 校验 XLSX 文件并一次读取工作簿数据。 */
const importFile = async (file, name = file.name) => {
  const version = ++fileVersion
  busy.value = true
  try {
    const result = await readWorkbook(file)
    if (version === fileVersion) await setWorkbook(result, name)
  } catch (error) {
    ElMessage.error(`导入失败：${error.message}`)
  } finally {
    if (version === fileVersion) busy.value = false
  }
}
/** 在写入前再次检查指定单元格的模板保护和额外禁用状态。 */
const canEditCell = async (address, name = sheetName.value) => {
  const { s } = await parseCellRange(address, address)
  return (
    settings.value.editing &&
    !workbook.value?.Sheets[name]?.[address]?.f &&
    !(settings.value.lockOriginal && originals.value[name]?.[address]) &&
    !isCellInRegion(regions.value, name, s.r, s.c)
  )
}
/** 保存实际输入并刷新当前工作表预览。 */
const editCell = async ({ address, value }) => {
  const version = fileVersion, name = sheetName.value
  if (!(await canEditCell(address, name)) || version !== fileVersion || name !== sheetName.value || busy.value) return
  updateCell(workbook.value, name, address, value)
  recordHistory(); await refreshView()
}
/** 仅对允许编辑的当前单元格应用明确样式。 */
const formatCell = async (change) => {
  const address = selection.value?.end, version = fileVersion, name = sheetName.value
  if (!settings.value.formatting || !address || !(await canEditCell(address, name))) return
  if (version !== fileVersion || name !== sheetName.value || !settings.value.formatting || busy.value) return
  const sheet = workbook.value.Sheets[name]
  sheet[address] ||= { t: 's', v: '' }
  const style = { ...sheet[address].s }
  if (change.bold !== undefined) style.font = { ...style.font, bold: change.bold }
  if (change.horizontal) style.alignment = { ...style.alignment, horizontal: change.horizontal }
  if (change.fill) style.fill = { patternType: 'solid', fgColor: { rgb: change.fill.replace('#', '') } }
  sheet[address].s = style
  recordHistory(); await refreshView()
}
/** 在工作表底部增加空白填写行，不改变已有单元格坐标。 */
const addRow = async () => {
  if (!settings.value.editing || !settings.value.addRows || busy.value) return
  const version = fileVersion, name = sheetName.value
  const { default: xlsx } = await import('xlsx-js-style')
  if (version !== fileVersion || name !== sheetName.value || !settings.value.editing || !settings.value.addRows || busy.value) return
  const sheet = workbook.value.Sheets[name],
    row = view.value.rows.length,
    columns = view.value.columns.length
  if (!columns) {
    ElMessage.info('空工作表没有列结构')
    return
  }
  if (row >= 1048576) { ElMessage.warning('已达到 Excel 最大行数'); return }
  sheet['!ref'] = `A1:${xlsx.utils.encode_cell({ r: row, c: columns - 1 })}`
  recordHistory(); await refreshView()
}
/** 删除没有原文和额外禁用内容的选中行，并同步后续权限坐标。 */
const removeRow = async () => {
  if (!settings.value.editing || !settings.value.removeRows || !selection.value?.end || busy.value) return
  const version = fileVersion, name = sheetName.value, address = selection.value.end
  // Excel 公式可能引用其他工作表的行；缺少完整公式引擎时禁止移动这些引用。
  if (
    workbook.value.SheetNames.some((name) =>
      Object.values(workbook.value.Sheets[name]).some((cell) => cell?.f)
    )
  ) {
    ElMessage.warning('工作簿包含公式，暂不支持删除行，以免破坏公式引用')
    return
  }
  const range = await parseCellRange(address, address),
    row = range.s.r
  if (version !== fileVersion || name !== sheetName.value || !settings.value.editing || !settings.value.removeRows || busy.value || !view.value.rows[row]) return
  if (
    view.value.rows[row].some(
      (cell, column) =>
        (settings.value.lockOriginal && originals.value[sheetName.value]?.[cell.address]) ||
        isCellInRegion(regions.value, sheetName.value, row, column)
    )
  ) {
    ElMessage.warning('该行含受保护内容，不能删除')
    return
  }
  if (view.value.merges.some((merge) => row >= merge.s.r && row <= merge.e.r)) {
    ElMessage.warning('请勿删除包含合并单元格的行')
    return
  }
  const { default: xlsx } = await import('xlsx-js-style')
  if (version !== fileVersion || name !== sheetName.value || !settings.value.editing || !settings.value.removeRows || busy.value) return
  const sheet = workbook.value.Sheets[name]
  const count = view.value.rows.length,
    columns = view.value.columns.length
  for (let r = row; r < count; r++)
    for (let c = 0; c < columns; c++) {
      const address = xlsx.utils.encode_cell({ r, c }),
        nextAddress = xlsx.utils.encode_cell({ r: r + 1, c })
      if (sheet[nextAddress]) sheet[address] = sheet[nextAddress]
      else delete sheet[address]
      if (originals.value[sheetName.value][nextAddress]) originals.value[sheetName.value][address] = true
      else delete originals.value[sheetName.value][address]
    }
  if (count > 1) sheet['!ref'] = `A1:${xlsx.utils.encode_cell({ r: count - 2, c: columns - 1 })}`
  else delete sheet['!ref']
  sheet['!merges'] = (sheet['!merges'] || []).map((merge) =>
    merge.s.r > row ? { s: { ...merge.s, r: merge.s.r - 1 }, e: { ...merge.e, r: merge.e.r - 1 } } : merge
  )
  regions.value = regions.value.map((region) =>
    region.sheetName === sheetName.value && region.range.s.r > row
      ? {
          ...region,
          range: {
            s: { ...region.range.s, r: region.range.s.r - 1 },
            e: { ...region.range.e, r: region.range.e.r - 1 },
          },
          start: xlsx.utils.encode_cell({ ...region.range.s, r: region.range.s.r - 1 }),
          end: xlsx.utils.encode_cell({ ...region.range.e, r: region.range.e.r - 1 }),
        }
      : region
  )
  selection.value = null
  recordHistory(); await refreshView()
}
/** 用户切换工作表时刷新展示，文件载入由 setWorkbook 负责，避免重复读取。 */
const changeSheet = () => {
  selection.value = null
  refreshView()
}
/** 允许业务页面通过源文件属性直接初始化工作台。 */
watch(
  () => props.sourceFile,
  (source) => {
    if (source) importFile(source, props.sourceName)
  },
  { immediate: true }
)
</script>
