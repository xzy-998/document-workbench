<template>
  <section class="section-card">
    <!-- 工作表编辑区，范围权限和原文保护共同控制输入。 -->
    <div class="section-title">
      <div>
        <h3>表格正文编辑</h3>
        <p>
          {{ lockOriginal ? '模板原有内容受保护，只能填写空白单元格' : '原文保护已关闭，可编辑单元格内容' }}
        </p>
      </div>
    </div>
    <cellFormat
      v-if="formatting"
      :address="selection?.end"
      :disabled="!selectedCell || selectedLocked"
      :style="selectedCell?.style"
      @format="emit('format', $event)"
    />
    <div v-if="addRows || removeRows" class="action-bar">
      <el-button v-if="addRows" @click="emit('add-row')">新增空白行</el-button
      ><el-button
        v-if="removeRows"
        :disabled="selectedLocked || !selection?.end"
        type="danger"
        plain
        @click="emit('remove-row')"
        >删除选中行</el-button
      >
    </div>
    <div ref="sheetRef" class="sheet-scroll" @paste="handlePaste" @keydown="handleKeydown">
      <table class="sheet-table">
        <colgroup><col style="width: 42px" /><col v-for="(column, index) in view.columns" :key="column" :style="{ width: view.columnWidths?.[index] ? `${view.columnWidths[index]}ch` : undefined }" /></colgroup>
        <thead>
          <tr>
            <th class="row-number"></th>
            <th v-for="column in view.columns" :key="column">{{ column }}</th>
          </tr>
        </thead>
        <tbody>
          <tr v-for="(row, localRow) in visibleRows" :key="localRow" :style="{ height: view.rowHeights?.[pageStart + localRow] ? `${view.rowHeights[pageStart + localRow]}pt` : undefined }">
            <th>{{ pageStart + localRow + 1 }}</th>
            <template v-for="(cell, column) in row" :key="cell.address"
              ><td
                v-if="!isMergedChild(pageStart + localRow, column)"
                :colspan="getSpan(pageStart + localRow, column).columns"
                :rowspan="getSpan(pageStart + localRow, column).rows"
                :class="{
                  locked: isLocked(pageStart + localRow, column),
                  selected: selection?.end === cell.address,
                  'extra-locked': isExtraLocked(pageStart + localRow, column),
                }"
                :style="getCellPresentation(cell)"
                :data-cell="cell.address"
                @click="selectCell($event, cell.address)"
              >
                <input
                  v-if="!cell.formula && !isLocked(pageStart + localRow, column)"
                  :value="cell.value"
                  :aria-label="`${sheetName} ${cell.address}`"
                  @input="emit('edit', { address: cell.address, value: $event.target.value })"
                /><span v-else :title="cell.formula ? `=${cell.formula}（Excel 打开后计算）` : ''">{{
                  cell.display
                }}</span>
              </td></template
            >
          </tr>
        </tbody>
      </table>
    </div>
    <el-empty v-if="!view.rows.length" description="当前工作表没有单元格" />
    <div v-if="view.rows.length > 50" class="sheet-pagination">
      <el-pagination
        v-model:current-page="page"
        layout="prev, pager, next"
        :total="pageRanges.length"
        :page-size="1"
      />
    </div>
    <p class="feature-note" style="padding: 12px 16px; margin: 0">
      公式予以保留，编辑数据后由 Excel 打开文件时重新计算。
    </p>
  </section>
</template>
<script setup>
import { computed, defineAsyncComponent, nextTick, ref, watch } from 'vue'
import { getSheetPageRanges, isCellInRegion } from '../sheetModel.js'
import { getCellPresentation } from '../cellFormat/cellStyles.js'
const cellFormat = defineAsyncComponent(() => import('../cellFormat/cellFormat.vue'))
const props = defineProps({
  view: Object,
  sheetName: String,
  regions: Array,
  originals: Object,
  lockOriginal: Boolean,
  selection: Object,
  formatting: Boolean,
  editing: { type: Boolean, default: true },
  clipboard: Boolean,
  addRows: Boolean,
  removeRows: Boolean,
})
const emit = defineEmits(['edit', 'select', 'format', 'add-row', 'remove-row', 'paste', 'history'])
const page = ref(1), sheetRef = ref()
/** 合并区域保持在同一页，避免跨页内容消失。 */
const pageRanges = computed(() => getSheetPageRanges(props.view.rows.length, props.view.merges))
/** 计算当前分页的首行索引。 */
const pageStart = computed(() => pageRanges.value[page.value - 1]?.start || 0)
/** 仅渲染当前页的五十行，避免大表格一次创建过多输入框。 */
const visibleRows = computed(() => props.view.rows.slice(pageStart.value, pageRanges.value[page.value - 1]?.end || 0))
/** 查找当前选中单元格的数据和样式。 */
const selectedCell = computed(() =>
  props.view.rows.flat().find((cell) => cell.address === props.selection?.end)
)
/** 判断当前选中单元格是否受到权限限制。 */
const selectedLocked = computed(() => {
  const row = props.view.rows.findIndex((items) =>
    items.some((cell) => cell.address === props.selection?.end)
  )
  const column =
    row < 0 ? -1 : props.view.rows[row].findIndex((cell) => cell.address === props.selection?.end)
  return row < 0 || isLocked(row, column)
})
/** 判断单元格是否位于额外禁用区域内。 */
const isExtraLocked = (row, column) => isCellInRegion(props.regions, props.sheetName, row, column)
/** 结合原始内容和额外区域判断单元格是否可编辑。 */
const isLocked = (row, column) =>
  !props.editing || !!props.view.rows[row]?.[column]?.formula || isExtraLocked(row, column) ||
  (props.lockOriginal && !!props.originals[props.view.rows[row]?.[column]?.address])
/** 判断合并范围中不是起点的单元格，避免重复渲染。 */
const isMergedChild = (row, column) =>
  props.view.merges.some(
    (merge) =>
      row >= merge.s.r &&
      row <= merge.e.r &&
      column >= merge.s.c &&
      column <= merge.e.c &&
      (row !== merge.s.r || column !== merge.s.c)
  )
/** 获取合并起点对应的跨行和跨列数量。 */
const getSpan = (row, column) => {
  const merge = props.view.merges.find((item) => item.s.r === row && item.s.c === column)
  return { rows: merge ? merge.e.r - merge.s.r + 1 : 1, columns: merge ? merge.e.c - merge.s.c + 1 : 1 }
}
/** 点击更新单元格选择，Shift 点击扩展到结束地址。 */
const selectCell = (event, address) =>
  emit('select', {
    start: event.shiftKey && props.selection?.start ? props.selection.start : address,
    end: address,
  })
/** 表格直接粘贴统一交给父工作区完整校验，不由浏览器改写输入框。 */
const handlePaste = (event) => { event.preventDefault(); if (props.clipboard && props.editing) emit('paste', event.clipboardData.getData('text/plain')) }
/** 历史快捷键走父级权限判断，关闭后不执行浏览器局部撤销。 */
const handleKeydown = (event) => { if ((event.ctrlKey || event.metaKey) && ['z', 'y'].includes(event.key.toLowerCase())) { event.preventDefault(); emit('history', event.key.toLowerCase() === 'y' || event.shiftKey ? 'redo' : 'undo') } }
/** 地址定位时先切换到实际分页，再聚焦已经挂载的目标输入。 */
watch(() => props.selection?.end, async (address) => {
  if (!address) return
  const row = Number(address.match(/\d+$/)?.[0]) - 1
  const index = pageRanges.value.findIndex(range => row >= range.start && row < range.end)
  if (index >= 0) page.value = index + 1
  await nextTick()
  const cell = sheetRef.value?.querySelector(`[data-cell="${address}"]`)
  cell?.scrollIntoView({ block: 'nearest', inline: 'nearest' })
})
/** 行删除后校正最后一页，避免展示已经不存在的页码。 */
watch(() => pageRanges.value.length, (length) => { page.value = Math.max(1, Math.min(page.value, length)) })
/** 切换工作表时从第一页开始展示。 */
watch(
  () => props.sheetName,
  () => {
    page.value = 1
  }
)
</script>
<style scoped>
.sheet-scroll {
  width: 100%;
  overflow: auto;
  max-height: 560px;
}
.sheet-table {
  border-collapse: collapse;
  min-width: 100%;
  table-layout: fixed;
}
.sheet-table th {
  background: #eef2f7;
  color: #65768a;
  font-size: 12px;
  font-weight: 400;
  padding: 8px;
  border: 1px solid #dbe2ea;
}
.sheet-table td {
  border: 1px solid #dbe2ea;
  min-width: 150px;
  height: 42px;
  padding: 9px 12px;
  font-size: 13px;
  vertical-align: middle;
}
.sheet-table td input {
  width: 100%;
  min-width: 140px;
  padding: 0;
  border: 0;
  background: transparent;
  color: inherit;
  outline: none;
}
.sheet-table td.locked {
  color: #334155;
}
.sheet-table td.extra-locked {
  box-shadow: inset 0 0 0 1px #e58084;
}
.sheet-table td.selected {
  outline: 2px solid #2563eb;
  outline-offset: -2px;
}
.row-number {
  width: 42px;
}
.sheet-pagination {
  padding: 14px;
}
</style>
