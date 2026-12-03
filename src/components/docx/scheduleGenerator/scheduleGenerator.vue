<template>
  <section class="section-card">
    <!-- 原排班表的数据与标题配置区。 -->
    <div class="section-title"><div><h3>原排班表 · docx.js 完整示例</h3><p>保留工作日、周末、多行文字、图片和第二张表，让原代码中的配置可以直接操作</p></div></div>
    <div class="section-content">
      <el-form label-position="top">
        <div class="form-row"><el-form-item label="主标题"><el-input v-model="form.title" /></el-form-item><el-form-item label="副标题"><el-input v-model="form.subtitle" /></el-form-item></div>
        <div class="form-row"><el-form-item label="页眉"><el-input v-model="form.header" /></el-form-item><el-form-item label="页脚"><el-input v-model="form.footer" /></el-form-item></div>
      </el-form>
      <div class="schedule-scroll"><table class="schedule-table"><thead><tr><th v-for="(period, index) in form.periods" :key="index">{{ period }}</th></tr></thead><tbody><tr v-for="(row, rowIndex) in form.weekdays" :key="rowIndex"><td v-for="(text, column) in row" :key="column"><el-input v-model="form.weekdays[rowIndex][column]" type="textarea" :rows="2" :aria-label="`${row[0]} ${form.periods[column]}`" /></td></tr><tr v-for="(row, rowIndex) in form.weekends" :key="`weekend${rowIndex}`"><td><el-input v-model="form.weekends[rowIndex][0]" :aria-label="`周末 ${rowIndex + 1}`" /></td><td colspan="4"><el-input v-model="form.weekends[rowIndex][1]" type="textarea" :rows="2" :aria-label="`${row[0]} 内容`" /></td></tr></tbody></table></div>
      <!-- 段落、表格、图片与分页的独立功能控制区。 -->
      <div class="switch-grid"><label v-for="option in featureOptions" :key="option.key"><span>{{ option.label }}</span><el-switch :model-value="features[option.key]" :disabled="Boolean(settings)" @change="localFeatures[option.key] = $event" :aria-label="option.label" /></label></div>
      <details class="schedule-settings"><summary>字体、段落和表格尺寸</summary><el-form label-position="top">
        <div class="form-row"><el-form-item label="字体"><el-select v-model="form.font"><el-option v-for="font in ['宋体', '仿宋', '微软雅黑']" :key="font" :value="font" /></el-select></el-form-item><el-form-item label="字号（pt）"><el-input-number v-model="form.fontSize" :min="8" :max="24" /></el-form-item><el-form-item label="文字颜色"><el-color-picker v-model="form.color" /></el-form-item><el-form-item label="单元格背景"><el-color-picker v-model="form.fill" /></el-form-item></div>
        <div class="form-row"><el-form-item label="段落对齐"><el-select v-model="form.alignment"><el-option label="左对齐" value="left" /><el-option label="居中" value="center" /><el-option label="右对齐" value="right" /></el-select></el-form-item><el-form-item label="段落左缩进（twip）"><el-input-number v-model="form.indent" :min="0" :max="600" /></el-form-item><el-form-item label="单元格边距（twip）"><el-input-number v-model="form.cellPadding" :min="0" :max="300" /></el-form-item><el-form-item label="最小行高（twip）"><el-input-number v-model="form.rowHeight" :min="200" :max="1000" /></el-form-item></div>
        <el-form-item label="边框颜色"><el-color-picker v-model="form.borderColor" /></el-form-item>
      </el-form></details>
      <p class="feature-note">图片使用原项目的示例图，可选择新图片替换。字号按 pt 设置；纵向合并、浮动页眉图、书签和超链接会写入真实 DOCX。</p>
      <input type="file" accept="image/png,image/jpeg" aria-label="替换排班图片" @change="readImage" />
      <!-- 文件生成和下载操作区。 -->
      <div class="action-bar"><el-button type="primary" :loading="busy" @click="generateFile(false)">生成并载入排班表</el-button><el-button v-if="exportEnabled" :loading="busy" @click="generateFile(true)">直接下载排班 DOCX</el-button></div>
    </div>
  </section>
</template>
<script setup>
import { computed, ref } from 'vue'
import { ElMessage } from 'element-plus'
import { generateScheduleDocument } from './scheduleDocument.js'
import { downloadFile } from '../../../shared/downloadFile.js'
const emit = defineEmits(['generated'])
const props = defineProps({ settings: { type: Object, default: null }, exportEnabled: { type: Boolean, default: true } })
const busy = ref(false), image = ref(null)
const form = ref({ title: '一周工作与生活排班表', subtitle: '原项目示例 · 配置化生成', header: '页眉示例', footer: '页脚示例', font: '宋体', fontSize: 10, color: '#25364B', fill: '#DDEBF7', borderColor: '#64748B', alignment: 'center', indent: 0, cellPadding: 100, rowHeight: 400,
  periods: ['/', '早上', '下午', '晚上', '凌晨'],
  weekdays: ['周一', '周二', '周三', '周四', '周五'].map((day) => [day, '起床\n上班\n打瞌睡', '摸鱼\n下班', '健身\n看直播', '睡觉']), weekends: [['周六', '摆烂'], ['周日', '摆烂']],
})
// 排班生成能力映射：各值独立控制对应内容，landscape 控制页面方向。
const featureOptions = [
  { key: 'header', label: '排班页眉' }, { key: 'footer', label: '排班页脚与页码' }, { key: 'tables', label: '工作日与周末表格' }, { key: 'multiline', label: '单元格多行文字' }, { key: 'weekendMerge', label: '周末横向合并' }, { key: 'verticalMerge', label: '纵向合并示例' }, { key: 'images', label: '排班正文图片' }, { key: 'headerImage', label: '浮动页眉图片' }, { key: 'secondPage', label: '第二张表与分页' }, { key: 'styles', label: '单元格底色' }, { key: 'borders', label: '表格边框' }, { key: 'links', label: '书签与超链接示例' }, { key: 'landscape', label: '排班横向页面' },
]
const localFeatures = ref(Object.fromEntries(featureOptions.map((item) => [item.key, item.key !== 'landscape'])))
/** 生成内容以主控制面板为准，单独使用时仍支持组件内部配置。 */
const features = computed(() => Object.fromEntries(Object.entries(localFeatures.value).map(([key, value]) => [key, props.settings ? props.settings['schedule' + key[0].toUpperCase() + key.slice(1)] !== false : value])))
/** 读取图片并等比缩放，先获得真实尺寸再生成文档。 */
const prepareImage = async (file) => {
  const bitmap = await createImageBitmap(file), ratio = Math.min(1, 180 / bitmap.width, 100 / bitmap.height)
  const result = { bytes: await file.arrayBuffer(), width: Math.round(bitmap.width * ratio), height: Math.round(bitmap.height * ratio) }
  bitmap.close()
  return result
}
/** 替换示例图片，读取失败时不覆盖已经选好的图片。 */
const readImage = async (event) => {
  const file = event.target.files[0]
  event.target.value = ''
  if (!file) return
  try { image.value = await prepareImage(file) } catch (error) { ElMessage.error(`图片读取失败：${error.message}`) }
}
/** 按当前开关生成同一份文档，下载或交由工作区载入。 */
const generateFile = async (download) => {
  if (busy.value || props.settings?.schedule === false || (download && !props.exportEnabled)) return
  const settings = props.settings
  busy.value = true
  try {
    // 原示例图片在确实需要图片且用户尚未替换时才读取。
    if (!image.value && (features.value.images || (features.value.header && features.value.headerImage))) {
      const response = await fetch('/examples/schedule-image.jpg')
      if (!response.ok) throw new Error('排班示例图片读取失败')
      image.value = await prepareImage(await response.blob())
    }
    if (!form.value.color || !form.value.fill || !form.value.borderColor) throw new Error('请选择文字、背景和边框颜色')
    const file = await generateScheduleDocument(form.value, features.value, image.value), name = `${form.value.title || '排班表'}.docx`
    if (settings !== props.settings || props.settings?.schedule === false || (download && !props.exportEnabled)) return
    if (download) downloadFile(file, name)
    else emit('generated', { file, name })
  } catch (error) { ElMessage.error(`生成失败：${error.message}`) } finally { busy.value = false }
}
</script>
<style scoped>
.schedule-scroll { overflow: auto; margin-bottom: 16px; }
.schedule-table { width: 100%; min-width: 640px; border-collapse: collapse; }
.schedule-table th, .schedule-table td { padding: 8px; border: 1px solid var(--border-color); }
.schedule-table th { background: #edf3ff; font-size: 13px; }
.schedule-table td:first-child { width: 90px; }
.schedule-settings { margin: 16px 0; }
.schedule-settings summary { cursor: pointer; font-size: 13px; margin-bottom: 14px; }
</style>
