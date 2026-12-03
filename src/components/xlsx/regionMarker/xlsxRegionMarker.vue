<template>
  <section class="section-card">
    <div class="section-title">
      <div>
        <h3>区域权限标记</h3>
        <p>模板原有内容默认不可修改，无需标记；空白单元格可按需额外禁用。</p>
      </div>
    </div>
    <!-- 单元格范围配置与权限列表区。 -->
    <div class="section-content">
      <div class="range-row">
        <el-input v-model="rangeStart" placeholder="A1" aria-label="开始单元格" /><span>至</span
        ><el-input v-model="rangeEnd" placeholder="B3" aria-label="结束单元格" /><el-button
          type="danger"
          plain
          @click="addRegion"
          >标记不可编辑区域</el-button
        ><el-button v-if="clearEnabled" :disabled="!regions.length" @click="emit('update:regions', [])"
          >清空区域</el-button
        >
      </div>
      <div v-if="settings.regionTransfer" class="action-bar"><el-button @click="exportRegions">导出区域配置</el-button><el-button @click="regionInput.click()">导入区域配置</el-button><input ref="regionInput" class="file-input" type="file" accept=".json" aria-label="导入 XLSX 区域配置" @change="importRegions" /></div>
      <p class="feature-note">点击表格单元格会更新开始地址；按住 Shift 点击另一单元格选择结束地址。</p>
      <div v-for="region in regions" :key="region.id" class="region-item">
        <span>{{ region.sheetName }} · {{ region.start }}:{{ region.end }} · 不可编辑</span
        ><el-button text type="danger" @click="removeRegion(region.id)">删除</el-button>
      </div>
    </div>
  </section>
</template>
<script setup>
import { ref, watch } from 'vue'
import { ElMessage } from 'element-plus'
import { downloadFile } from '../../../shared/downloadFile.js'
import { parseRegionFile, serializeRegionFile } from '../../../shared/regionFile.js'
import { parseCellRange } from '../sheetModel.js'
const props = defineProps({
  regions: Array,
  settings: { type: Object, default: () => ({}) },
  sheetNames: Array,
  sheetName: String,
  selection: Object,
  rowCount: Number,
  columnCount: Number,
  clearEnabled: { type: Boolean, default: true },
})
const emit = defineEmits(['update:regions'])
const rangeStart = ref('A1'),
  rangeEnd = ref('A1')
const regionInput = ref()
/** 导出所有工作表的区域配置，保留明确的工作表名和行列坐标。 */
const exportRegions = () => { if (props.settings.regionTransfer) downloadFile(new Blob([serializeRegionFile('xlsx', props.regions)], { type: 'application/json' }), 'XLSX区域配置.json') }
/** 校验工作表和范围后替换区域，不从其他字段推测坐标。 */
const importRegions = async (event) => {
  const sheetNames = props.sheetNames
  const file = event.target.files[0]; event.target.value = ''
  if (!file || !props.settings.regionTransfer) return
  try { if (file.size > 1024 * 1024) throw new Error('区域配置不能超过 1 MB'); const regions = parseRegionFile(await file.text(), 'xlsx', { sheetNames }); if (sheetNames === props.sheetNames && props.settings.regionTransfer) emit('update:regions', regions) }
  catch (error) { ElMessage.error(`区域导入失败：${error.message}`) }
}
/** 校验范围属于当前实际工作表后创建额外禁用配置。 */
const addRegion = async () => {
  try {
    const range = await parseCellRange(rangeStart.value, rangeEnd.value)
    if (range.e.r >= props.rowCount || range.e.c >= props.columnCount) throw new Error('范围超出当前工作表')
    emit('update:regions', [
      ...props.regions,
      {
        id: crypto.randomUUID(),
        sheetName: props.sheetName,
        start: rangeStart.value.toUpperCase(),
        end: rangeEnd.value.toUpperCase(),
        range,
      },
    ])
  } catch (error) {
    ElMessage.error(error.message)
  }
}
/** 删除指定的单元格禁用范围。 */
const removeRegion = (id) =>
  emit(
    'update:regions',
    props.regions.filter((region) => region.id !== id)
  )
/** 将表格选区同步到范围配置，不推测其他地址。 */
watch(
  () => props.selection,
  (selection) => {
    if (selection?.start) {
      rangeStart.value = selection.start
      rangeEnd.value = selection.end
    }
  },
  { deep: true }
)
</script>
<style scoped>
.range-row {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  margin-bottom: 12px;
}
.range-row > * {
  margin-right: 10px;
  margin-bottom: 8px;
}
.range-row .el-input {
  width: 90px;
}
.region-item {
  display: flex;
  align-items: center;
  justify-content: space-between;
}
</style>
