<template>
  <section class="section-card">
    <!-- 原报告模板字段与循环数据填写区。 -->
    <div class="section-title"><div><h3>原报告模板填充</h3><p>沿用原“点击下载模板”的报告版式、文字循环和图片循环</p></div></div>
    <div class="section-content">
      <el-form label-position="top"><el-form-item label="报告事件名称"><el-input v-model="form.name" /></el-form-item><el-form-item label="事件等级／多行内容"><el-input v-model="form.textarea" type="textarea" :rows="3" /></el-form-item><el-form-item label="事件描述循环数据"><div class="report-items"><div v-for="(item, index) in form.thinglist" :key="index" class="report-item"><el-input v-model="item.name" :aria-label="`描述 ${index + 1} 名称`" /><el-input v-model="item.thing" :aria-label="`描述 ${index + 1} 内容`" /><el-button @click="removeItem(index)">删除</el-button></div><el-button @click="addItem">新增描述</el-button></div></el-form-item></el-form>
      <!-- 原模板功能控制和图片尺寸区。 -->
      <div class="switch-grid"><label><span>按换行分段填充</span><el-switch :model-value="features.lines" :disabled="Boolean(settings)" @change="localFeatures.lines = $event" aria-label="按换行分段填充" /></label><label><span>事件描述循环</span><el-switch :model-value="features.items" :disabled="Boolean(settings)" @change="localFeatures.items = $event" aria-label="事件描述循环" /></label></div>
      <templateImages v-show="!settings || settings.reportImages" v-model:images="images" :enabled="features.images" :controlled="Boolean(settings)" @update:enabled="localFeatures.images = $event" :loading="imageBusy" @loading="imageBusy = $event" />
      <div class="action-bar"><el-button v-if="!settings || settings.reportImages" :loading="imageBusy" @click="loadExampleImages">载入原示例两张图片</el-button><el-button v-if="exportEnabled && (!settings || settings.reportTemplateDownload)" @click="downloadTemplate">下载原报告模板</el-button></div>
      <p class="feature-note">字段沿用原模板：name、textarea、thinglist、imglist。图片先全部读取完成，再按文件名确定对应尺寸，避免异步读取顺序影响导出。</p>
      <!-- 原下载入口与新工作台载入操作区。 -->
      <div class="action-bar"><el-button type="primary" :loading="busy" :disabled="imageBusy" @click="generateFile(false)">填充并载入报告</el-button><el-button v-if="exportEnabled" :loading="busy" :disabled="imageBusy" @click="generateFile(true)">点击下载模板填充结果</el-button></div>
    </div>
  </section>
</template>
<script setup>
import { computed, defineAsyncComponent, ref } from 'vue'
import { ElMessage } from 'element-plus'
import { fillReportTemplate } from './reportTemplate.js'
import { downloadFile } from '../../../shared/downloadFile.js'
const templateImages = defineAsyncComponent(() => import('../templateImages/templateImages.vue'))
const emit = defineEmits(['generated'])
const props = defineProps({ settings: { type: Object, default: null }, exportEnabled: { type: Boolean, default: true } })
const busy = ref(false), imageBusy = ref(false), images = ref([]), templateFile = ref(null)
const form = ref({ name: '测试', textarea: '第一行事件等级\n第二行补充说明', thinglist: [{ name: '测试', thing: '上班' }, { name: '测试', thing: '下班' }] })
const localFeatures = ref({ lines: true, items: true, images: false })
/** 生成内容以主控制面板为准，单独使用时仍支持组件内部配置。 */
const features = computed(() => Object.fromEntries(Object.entries(localFeatures.value).map(([key, value]) => [key, props.settings ? props.settings['report' + key[0].toUpperCase() + key.slice(1)] !== false : value])))
/** 按原模板的 name 和 thing 字段添加一条事件描述。 */
const addItem = () => form.value.thinglist.push({ name: '', thing: '' })
/** 删除用户指定的事件描述，不影响其他循环数据。 */
const removeItem = (index) => form.value.thinglist.splice(index, 1)
/** 只在需要模板时读取一次原报告资源，失败时允许用户再次操作。 */
const readTemplate = async () => {
  if (templateFile.value) return templateFile.value
  const response = await fetch('/examples/report-template.docx')
  if (!response.ok) throw new Error('原报告模板读取失败')
  templateFile.value = await response.blob()
  return templateFile.value
}
/** 并行读取原示例两张图片，完成后一次性发布图片数组。 */
const loadExampleImages = async () => {
  imageBusy.value = true
  try {
    const result = await Promise.all(['report-photo.jpg', 'report-image.png'].map(async (name) => {
      const response = await fetch(`/examples/${name}`)
      if (!response.ok) throw new Error(`示例图片读取失败：${name}`)
      const file = await response.blob(), bitmap = await createImageBitmap(file), ratio = Math.min(1, 500 / bitmap.width, 600 / bitmap.height)
      const image = { id: name, bytes: await file.arrayBuffer(), width: Math.round(bitmap.width * ratio), height: Math.round(bitmap.height * ratio) }
      bitmap.close()
      return image
    }))
    images.value = result
    localFeatures.value.images = true
  } catch (error) { ElMessage.error(error.message) } finally { imageBusy.value = false }
}
/** 下载原文件，方便查看原报告版式和变量定义。 */
const downloadTemplate = async () => { if (!props.exportEnabled || props.settings?.reportTemplateDownload === false) return; const settings = props.settings; try { const file = await readTemplate(); if (settings === props.settings && props.exportEnabled && props.settings?.reportTemplateDownload !== false) downloadFile(file, '原报告模板.docx') } catch (error) { ElMessage.error(error.message) } }
/** 使用同一份生成结果完成原下载能力或接入权限与编辑工作区。 */
const generateFile = async (download) => {
  if (busy.value || props.settings?.reportTemplate === false || (download && !props.exportEnabled)) return
  const settings = props.settings
  busy.value = true
  try {
    if (features.value.images && !images.value.length) throw new Error('请先选择图片或载入原示例图片')
    const file = await fillReportTemplate(await readTemplate(), form.value, images.value, features.value), name = '原报告模板_填充结果.docx'
    if (settings !== props.settings || props.settings?.reportTemplate === false || (download && !props.exportEnabled)) return
    if (download) downloadFile(file, name)
    else emit('generated', { file, name })
  } catch (error) { ElMessage.error(`模板填充失败：${error.message}`) } finally { busy.value = false }
}
</script>
<style scoped>
.report-items { width: 100%; }
.report-item { display: flex; margin-bottom: 10px; }
.report-item > .el-input { margin-right: 10px; }
@media (max-width: 600px) { .report-item { flex-wrap: wrap; } .report-item > .el-input { width: 100%; margin: 0 0 8px; } }
</style>
