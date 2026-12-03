<template>
  <section class="section-card">
    <!-- HTML 原生表格和合并开关区。 -->
    <div class="section-title"><div><h3>HTML 表格直接导出</h3><p>原 xlsx 导出方式：table_to_book，适合只需要数据与合并的场景</p></div></div>
    <div class="section-content"><label class="merge-control"><span>原表格交替合并</span><el-switch v-model="merged" :disabled="Boolean(settings)" aria-label="HTML 表格交替合并" /></label>
      <div class="html-table-scroll"><table ref="tableRef" class="html-table"><thead><tr><th>ID</th><th>姓名</th><th>数值 1</th><th>数值 2</th><th>数值 3</th></tr></thead><tbody><tr v-for="(row, index) in rows" :key="index"><template v-if="merged && index % 2 === 0"><td colspan="2" data-t="s">{{ row.id }} / {{ row.name }}</td></template><template v-else><td data-t="s">{{ row.id }}</td><td data-t="s">{{ row.name }}</td></template><td v-for="key in ['amount1', 'amount2', 'amount3']" :key="key" :data-t="row[key] === null ? 's' : 'n'" :data-v="row[key] === null ? '' : row[key]">{{ row[key] }}</td></tr></tbody></table></div>
      <p class="feature-note">导出读取这里完整的 HTML table。合并前保留 ID 和姓名，基础导出不包含网页 CSS 样式。</p>
      <!-- 两种导出目标操作区。 -->
      <div class="action-bar"><el-button v-if="exportEnabled" :loading="busy" @click="exportTable(true)">下载 HTML 表格 XLSX</el-button><el-button type="primary" :loading="busy" @click="exportTable(false)">HTML 表格载入工作区</el-button></div>
    </div>
  </section>
</template>
<script setup>
import { computed, ref } from 'vue'
import { ElMessage } from 'element-plus'
import { createHtmlTableWorkbook } from './htmlWorkbook.js'
import { exportWorkbook } from '../sheetModel.js'
import { downloadFile } from '../../../shared/downloadFile.js'
const props = defineProps({ settings: { type: Object, default: null }, rows: { type: Array, required: true }, exportEnabled: { type: Boolean, default: true } })
const emit = defineEmits(['generated'])
const tableRef = ref(), localMerged = ref(true), busy = ref(false)
/** 合并开关使用统一配置，独立组件保留本地控制。 */
const merged = computed({ get: () => props.settings ? props.settings.htmlMerges !== false : localMerged.value, set: value => { localMerged.value = value } })
/** 从已挂载的完整表格生成工作簿，下载和载入使用相同数据。 */
const exportTable = async (download) => {
  if (busy.value || (download && !props.exportEnabled) || (props.settings && (!props.settings.htmlExport || (download && !props.settings.exportFile)))) return
  const settings = props.settings
  busy.value = true
  try {
    const workbook = await createHtmlTableWorkbook(tableRef.value, 'HTML表格'), name = '原HTML表格.xlsx'
    const file = download ? await exportWorkbook(workbook, []) : null
    if (settings !== props.settings || props.settings?.htmlExport === false || (download && !props.exportEnabled)) return
    if (download) downloadFile(file, name)
    else emit('generated', { workbook, regions: [], name })
  } catch (error) { ElMessage.error(error.message) } finally { busy.value = false }
}
</script>
<style scoped>
.merge-control { display: flex; align-items: center; justify-content: space-between; max-width: 260px; margin-bottom: 14px; font-size: 13px; }
.html-table-scroll { overflow: auto; margin-bottom: 12px; }
.html-table { width: 100%; min-width: 520px; border-collapse: collapse; text-align: center; font-size: 13px; }
.html-table th, .html-table td { border: 1px solid var(--border-color); padding: 10px; }
.html-table th { background: #edf3ff; }
</style>
