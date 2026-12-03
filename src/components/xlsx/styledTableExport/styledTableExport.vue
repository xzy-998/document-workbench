<template>
  <section class="section-card">
    <!-- 原 XLSX 样式导出参数配置区。 -->
    <div class="section-title"><div><h3>xlsx-js-style 样式表格导出</h3><p>原“xlsx + xlsx-js-style 导出”，展示多层表头、合并、字体、边框、宽高和对齐</p></div></div>
    <div class="section-content"><el-form label-position="top">
      <div class="form-row"><el-form-item label="表格标题"><el-input v-model="form.title" /></el-form-item><el-form-item label="工作表名称"><el-input v-model="form.sheetName" maxlength="31" /></el-form-item></div>
      <div class="form-row"><el-form-item label="字体"><el-select v-model="form.font"><el-option v-for="font in ['宋体', '微软雅黑', '仿宋']" :key="font" :value="font" /></el-select></el-form-item><el-form-item label="字号（pt）"><el-input-number v-model="form.fontSize" :min="8" :max="30" /></el-form-item><el-form-item label="字体颜色"><el-color-picker v-model="form.fontColor" /></el-form-item><el-form-item label="填充颜色"><el-color-picker v-model="form.fill" /></el-form-item></div>
      <div class="form-row"><el-form-item label="水平对齐"><el-select v-model="form.horizontal"><el-option label="左对齐" value="left" /><el-option label="居中" value="center" /><el-option label="右对齐" value="right" /></el-select></el-form-item><el-form-item label="列宽（字符）"><el-input-number v-model="form.columnWidth" :min="8" :max="50" /></el-form-item><el-form-item label="行高（pt）"><el-input-number v-model="form.rowHeight" :min="15" :max="80" /></el-form-item></div>
    </el-form>
      <!-- 每项样式和合并能力控制区。 -->
      <div class="switch-grid"><label v-for="option in featureOptions" :key="option.key"><span>{{ option.label }}</span><el-switch :model-value="features[option.key]" :disabled="Boolean(settings)" @change="localFeatures[option.key] = $event" :aria-label="`样式表格${option.label}`" /></label></div>
      <p class="feature-note">字号使用库规定的 sz，颜色使用 RGB 对象。数值列保持数字类型；关闭合并后 ID 与姓名分别输出。</p>
      <div class="action-bar"><el-button v-if="exportEnabled" :loading="busy" @click="exportTable(true)">下载样式表格 XLSX</el-button><el-button type="primary" :loading="busy" @click="exportTable(false)">样式表格载入工作区</el-button></div>
    </div>
  </section>
</template>
<script setup>
import { computed, ref } from 'vue'
import { ElMessage } from 'element-plus'
import { createStyledTableWorkbook } from './styledWorkbook.js'
import { exportWorkbook } from '../sheetModel.js'
import { downloadFile } from '../../../shared/downloadFile.js'
const props = defineProps({ settings: { type: Object, default: null }, rows: { type: Array, required: true }, exportEnabled: { type: Boolean, default: true } })
const emit = defineEmits(['generated'])
const busy = ref(false)
const form = ref({ title: '表格', sheetName: '原样式表格', font: '宋体', fontSize: 14, fontColor: '#FF0000', fill: '#87CEEB', horizontal: 'center', columnWidth: 20, rowHeight: 24 })
// 输出能力映射：styles 控制样式总开关，其余 key 控制具体样式和结构。
const featureOptions = [{ key: 'styles', label: '单元格样式' }, { key: 'merges', label: '原表头和数据合并' }, { key: 'borders', label: '四边边框' }, { key: 'bold', label: '加粗' }, { key: 'italic', label: '斜体' }, { key: 'underline', label: '下划线' }, { key: 'wrap', label: '自动换行' }, { key: 'dimensions', label: '列宽和行高' }]
const localFeatures = ref(Object.fromEntries(featureOptions.map((option) => [option.key, true])))
/** 样式输出的每个子项由主控制面板控制，独立使用时沿用本地设置。 */
const features = computed(() => Object.fromEntries(Object.entries(localFeatures.value).map(([key, value]) => [key, props.settings ? props.settings['styled' + key[0].toUpperCase() + key.slice(1)] !== false : value])))
/** 生成原样式表格，下载文件和载入工作区共享同一生成结果。 */
const exportTable = async (download) => {
  if (busy.value || (download && !props.exportEnabled) || (props.settings && (!props.settings.styledExport || (download && !props.settings.exportFile)))) return
  const settings = props.settings
  busy.value = true
  try {
    if (!form.value.fontColor || !form.value.fill) throw new Error('请选择字体和填充颜色')
    const workbook = await createStyledTableWorkbook(props.rows, form.value, features.value), name = `${form.value.title || '样式表格'}.xlsx`
    const file = download ? await exportWorkbook(workbook, []) : null
    if (settings !== props.settings || props.settings?.styledExport === false || (download && !props.exportEnabled)) return
    if (download) downloadFile(file, name)
    else emit('generated', { workbook, regions: [], name })
  } catch (error) { ElMessage.error(error.message) } finally { busy.value = false }
}
</script>
