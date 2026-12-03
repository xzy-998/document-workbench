<template>
  <section class="section-card">
    <div class="section-title">
      <div>
        <h3>表格实时预览</h3>
        <p>当前工作表的只读填写结果</p>
      </div>
    </div>
    <!-- 不附加编辑权限色彩的预览列表区。 -->
    <div class="preview-scroll">
      <table>
        <colgroup><col v-for="(column, index) in view.columns" :key="column" :style="{ width: view.columnWidths?.[index] ? `${view.columnWidths[index]}ch` : undefined }" /></colgroup>
        <tbody>
          <tr v-for="(row, rowIndex) in visibleRows" :key="rowIndex" :style="{ height: view.rowHeights?.[pageStart + rowIndex] ? `${view.rowHeights[pageStart + rowIndex]}pt` : undefined }">
            <template v-for="(cell, column) in row" :key="cell.address"
              ><td
                v-if="!isChild(pageStart + rowIndex, column)"
                :colspan="getSpan(pageStart + rowIndex, column).columns"
                :rowspan="getSpan(pageStart + rowIndex, column).rows"
                :style="getCellPresentation(cell)"
              >
                {{ cell.display }}
              </td></template
            >
          </tr>
        </tbody>
      </table>
    </div>
    <div v-if="pagination && pageRanges.length > 1" class="action-bar"><el-pagination v-model:current-page="page" :total="pageRanges.length" :page-size="1" layout="prev, pager, next" /></div>
    <p class="feature-note" style="padding: 12px">当前显示第 {{ pageStart + 1 }} 至 {{ pageEnd }} 行，共 {{ view.rows.length }} 行；导出包含完整工作表。</p>
  </section>
</template>
<script setup>
import { computed, ref, watch } from 'vue'
import { getSheetPageRanges } from '../sheetModel.js'
import { getCellPresentation } from '../cellFormat/cellStyles.js'
const props = defineProps({ view: Object, pagination: { type: Boolean, default: true }, sheetName: String })
const page = ref(1)
/** 完整预览按合并边界分页，关闭分页能力时保留首屏预览。 */
const pageRanges = computed(() => getSheetPageRanges(props.view.rows.length, props.view.merges))
/** 获取当前预览的实际首行。 */
const pageStart = computed(() => props.pagination ? pageRanges.value[page.value - 1]?.start || 0 : 0)
/** 获取当前预览的实际结束行。 */
const pageEnd = computed(() => props.pagination ? pageRanges.value[page.value - 1]?.end || 0 : pageRanges.value[0]?.end || 0)
/** 仅读取当前页，完整表格可通过分页访问。 */
const visibleRows = computed(() => props.view.rows.slice(pageStart.value, pageEnd.value))
/** 工作表或行数变化时校正当前页码。 */
watch(() => [props.sheetName, pageRanges.value.length], () => { page.value = 1 })
/** 隐藏合并范围中被起点覆盖的单元格。 */
const isChild = (row, column) =>
  props.view.merges.some(
    (merge) =>
      row >= merge.s.r &&
      row <= merge.e.r &&
      column >= merge.s.c &&
      column <= merge.e.c &&
      (row !== merge.s.r || column !== merge.s.c)
  )
/** 读取合并范围并给预览设置相同的跨行跨列。 */
const getSpan = (row, column) => {
  const merge = props.view.merges.find((item) => item.s.r === row && item.s.c === column)
  return { rows: merge ? merge.e.r - merge.s.r + 1 : 1, columns: merge ? merge.e.c - merge.s.c + 1 : 1 }
}
</script>
<style scoped>
.preview-scroll {
  overflow: auto;
  padding: 20px;
}
.preview-scroll table {
  width: 100%;
  border-collapse: collapse;
  background: #fff;
}
.preview-scroll td {
  padding: 4px 8px;
  border: 1px solid #ccd6e2;
  font-size: 13px;
  min-width: 120px;
  line-height: 1.2;
}
</style>
