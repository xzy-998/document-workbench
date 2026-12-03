<template>
  <div v-show="settings.enabled">
    <!-- PDF 文件与分页操作区。 -->
    <section class="section-card">
      <div class="action-bar">
        <fileImport
          v-if="settings.importFile"
          extension=".pdf"
          label="导入 PDF"
          :loading="busy"
          @selected="setDocument({ file: $event, name: $event.name })"
        /><el-button v-if="settings.sample" @click="generatorVisible = !generatorVisible"
          >{{ generatorVisible ? '收起' : '展开' }}示例生成</el-button
        ><el-button v-if="settings.fileService" @click="toggleTransfer">文件服务示例</el-button>
        <pdfExport
          v-if="settings.exportFile && documentData"
          :file="file"
          :file-name="fileName"
          :bytes="documentData.bytes"
          :fields="documentData.fields"
          :values="values"
          :regions="regions"
          :settings="settings"
        /><span class="inline-status">{{ fileName }}</span>
      </div>
      <div v-if="documentData" class="action-bar">
        <template v-if="settings.pageNavigation"><el-button :disabled="pageIndex === 0" @click="pageIndex--">上一页</el-button
        ><el-input-number
          :model-value="pageIndex + 1"
          :min="1"
          :max="documentData.pages.length"
          aria-label="PDF页码"
          @change="setPage"
        /><span class="inline-status">/ {{ documentData.pages.length }} 页</span
        ><el-button :disabled="pageIndex === documentData.pages.length - 1" @click="pageIndex++"
          >下一页</el-button
        ></template><template v-if="settings.zoom"
          ><el-button :disabled="scale <= 0.5" @click="scale = Math.max(0.5, scale - 0.1)">缩小</el-button
          ><span class="inline-status">{{ Math.round(scale * 100) }}%</span
          ><el-button :disabled="scale >= 2" @click="scale = Math.min(2, scale + 0.1)">放大</el-button
          ><el-button @click="fitWidth">适合宽度</el-button></template
        >
      </div>
    </section>
    <section v-if="documentData && (settings.resetChanges || settings.valueTransfer)" class="section-card">
      <div class="action-bar">
        <el-button v-if="settings.resetChanges" :disabled="!Object.keys(values).length" @click="resetForm">重置表单填写</el-button>
        <template v-if="settings.valueTransfer && documentData.fields.length">
          <el-button :disabled="!Object.keys(values).length" @click="exportValues">导出填写值</el-button>
          <el-button @click="valueInput.click()">导入填写值</el-button>
          <input ref="valueInput" class="file-input" type="file" accept=".json,application/json" aria-label="导入 PDF 填写值" @change="importValues" />
        </template>
        <span class="feature-note">修改过的字段导出后会固化，未修改字段继续保留表单能力；填写值可另存 JSON 复用。</span>
      </div>
    </section>
    <pdfGenerator :settings="settings" v-show="settings.sample && generatorVisible" @generated="setDocument" />
    <!-- 文件服务独立按需加载区。 -->
    <fileTransfer v-if="transferVisited" v-show="transferVisible && settings.fileService" format="pdf" :settings="settings" :has-file="Boolean(documentData)" :get-file="getTransferFile" @received="setDocument" />
    <template v-if="documentData"
      ><pdfRegionMarker
        v-if="settings.marking"
        :file="file"
        v-model:regions="regions"
        v-model:drawing="drawing"
        :show-list="settings.regionList"
        :clear-enabled="settings.clearRegions"
        :settings="settings"
        :page-count="documentData.pages.length"
        @locate="pageIndex = $event" /><pdfThumbnails
        v-if="settings.thumbnails"
        :pages="documentData.pages"
        :page="pageIndex"
        :images="thumbnails"
        @select="pageIndex = $event" />
      <p v-if="!documentData.fields.length" class="feature-note">
        当前 PDF 没有可编辑的非旋转 AcroForm 字段，原有正文保持只读。可使用示例表单体验填写。
      </p>
      <div ref="previewShellRef">
        <pdfPreview
          v-if="pageSource && (settings.preview || settings.editing || settings.marking)"
          :source="pageSource"
          :page="pageIndex"
          :dimensions="documentData.pages[pageIndex]"
          :scale="scale"
          :fields="currentFields"
          v-model:values="values"
          :regions="regions"
          :editing="settings.editing"
          :marking="settings.marking"
          :drawing="drawing"
          @add-region="regions = [...regions, $event]"
          @thumbnail="saveThumbnail"
        /></div
    ></template>
    <el-empty v-else description="导入 PDF 或生成示例表单" />
  </div>
</template>
<script setup>
import { computed, defineAsyncComponent, markRaw, ref, watch } from 'vue'
import { ElMessage } from 'element-plus'
import { downloadFile } from '../../shared/downloadFile.js'
import { extractPdfPage, readPdfDocument, exportPdfDocument } from './pdfModel.js'
import { isFeatureEnabled } from '../controlPanel/featureSettings.js'
import { createPdfOptions } from './workbenchOptions.js'
const fileImport = defineAsyncComponent(() => import('../fileImport/fileImport.vue'))
const pdfGenerator = defineAsyncComponent(() => import('./generator/pdfGenerator.vue'))
const pdfRegionMarker = defineAsyncComponent(() => import('./regionMarker/pdfRegionMarker.vue'))
const pdfThumbnails = defineAsyncComponent(() => import('./thumbnails/pdfThumbnails.vue'))
const pdfPreview = defineAsyncComponent(() => import('./preview/pdfPreview.vue'))
const pdfExport = defineAsyncComponent(() => import('./export/pdfExport.vue'))
const fileTransfer = defineAsyncComponent(() => import('../fileTransfer/fileTransfer.vue'))
const props = defineProps({
  settings: { type: Object, default: () => ({}) },
  sourceFile: Blob,
  sourceName: { type: String, default: '合同文件.pdf' },
})
const emit = defineEmits(['document-change'])
/** 为独立使用的 PDF 组件补齐标准功能配置。 */
const settings = computed(() => { const options = { ...createPdfOptions(), ...props.settings }; return Object.fromEntries(Object.keys(options).map(key => [key, isFeatureEnabled('pdf', options, key)])) })
const previewShellRef = ref(),
  file = ref(null),
  fileName = ref(''),
  documentData = ref(null),
  pageIndex = ref(0),
  pageSource = ref(null),
  regions = ref([]),
  values = ref({}),
  drawing = ref(false),
  scale = ref(0.9),
  thumbnails = ref({}),
  generatorVisible = ref(true),
  busy = ref(false),
  transferVisible = ref(false),
  transferVisited = ref(false)
/** 只接受实际存在的整数页码，清空页码输入不会进入无效页面。 */
const setPage = (value) => { if (settings.value.pageNavigation && Number.isInteger(value) && value >= 1 && value <= documentData.value.pages.length) pageIndex.value = value - 1 }
/** 重置本次填写，不改变原文件或权限区域。 */
const resetForm = () => { if (settings.value.editing && settings.value.resetChanges) values.value = {} }
const valueInput = ref()
/** 导出当前填写值为 JSON，仅包含实际存在的表单字段。 */
const exportValues = () => {
  if (!settings.value.valueTransfer) return
  const fieldKeys = new Set(documentData.value.fields.map((field) => field.key))
  const exported = Object.fromEntries(Object.entries(values.value).filter(([key]) => fieldKeys.has(key)))
  if (!Object.keys(exported).length) { ElMessage.warning('暂无可导出的填写值'); return }
  downloadFile(new Blob([JSON.stringify({ version: 1, format: 'pdf', values: exported }, null, 2)], { type: 'application/json' }), 'PDF填写值.json')
}
/** 校验并导入填写值 JSON，未知字段拒绝，不覆盖当前文档结构。 */
const importValues = async (event) => {
  const file = event.target.files[0]
  event.target.value = ''
  if (!file || !settings.value.valueTransfer) return
  try {
    if (file.size > 1024 * 1024) throw new Error('填写值文件不能超过 1 MB')
    const data = JSON.parse(await file.text())
    if (!data || data.version !== 1 || data.format !== 'pdf' || !data.values || typeof data.values !== 'object' || Array.isArray(data.values)) throw new Error('填写值文件版本或结构不正确')
    const fieldKeys = new Set(documentData.value.fields.map((field) => field.key))
    const unknown = Object.keys(data.values).filter((key) => !fieldKeys.has(key))
    if (unknown.length) throw new Error(`包含当前文档不存在的字段：${unknown.slice(0, 3).join('、')}`)
    if (!settings.value.valueTransfer) return
    values.value = { ...data.values }
    ElMessage.success(`已导入 ${Object.keys(data.values).length} 个字段填写值`)
  } catch (error) { ElMessage.error(`填写值导入失败：${error.message}`) }
}
/** 关闭标记能力时退出绘制，不能继续通过已有指针动作新增区域。 */
watch(() => settings.value.marking, (enabled) => { if (!enabled) drawing.value = false })
/** 首次打开文件服务入口时加载，收起时保留请求结果。 */
const toggleTransfer = () => { transferVisited.value = true; transferVisible.value = !transferVisible.value }
/** 上传最新 PDF 表单填写结果和权限标记，避免上传原始空表单。 */
const getTransferFile = async () => {
  if (!documentData.value) throw new Error('当前没有 PDF 文件')
  const source = file.value, name = fileName.value, result = await exportPdfDocument(documentData.value.bytes, documentData.value.fields, values.value, regions.value)
  if (source !== file.value) throw new Error('PDF 已更换，请重新上传')
  return { file: result, name }
}
let loadVersion = 0,
  pageVersion = 0
/** 只传递当前 PDF 页面的真实可填写字段。 */
const currentFields = computed(
  () => documentData.value?.fields.filter((field) => field.page === pageIndex.value) || []
)
/** 按最新页码提取页面，过期结果不覆盖用户新选择。 */
const loadPage = async () => {
  if (!documentData.value) return
  const version = ++pageVersion
  pageSource.value = null
  const source = await extractPdfPage(documentData.value.document, pageIndex.value)
  // 旧页面提取完成后不能覆盖新页，避免表单与页面坐标短暂错配。
  if (version === pageVersion) pageSource.value = markRaw(source)
}
/** 由工作区一次解析导入或生成的 PDF 并重置填写状态。 */
const setDocument = async ({ file: source, name }) => {
  const version = ++loadVersion
  busy.value = true
  try {
    const data = await readPdfDocument(source)
    if (version !== loadVersion) return
    documentData.value = markRaw(data)
    file.value = markRaw(source)
    fileName.value = name
    regions.value = data.regions
    values.value = {}
    thumbnails.value = {}
    pageIndex.value = 0
    drawing.value = false
    generatorVisible.value = false
    emit('document-change', { file: source, name, fields: data.fields, regions: data.regions })
  } catch (error) {
    ElMessage.error(`PDF 读取失败：${error.message}`)
  } finally {
    if (version === loadVersion) busy.value = false
  }
}
/** 校验上传文件类型后交由统一 PDF 解析入口处理。 */
watch(
  () => props.sourceFile,
  (source) => {
    if (source) setDocument({ file: source, name: props.sourceName })
  },
  { immediate: true }
)
/** 按工作区实际宽度缩放页面，保留横向滚动能力。 */
const fitWidth = () => {
  if (!previewShellRef.value || !documentData.value) return
  const page = documentData.value.pages[pageIndex.value],
    width = page.rotation % 180 ? page.height : page.width
  scale.value = Math.max(0.5, Math.min(2, (previewShellRef.value.clientWidth - 90) / width))
}
/** 保存已经渲染页面的缩略图，不重复解析源 PDF。 */
const saveThumbnail = ({ page, image }) => {
  thumbnails.value[page] = image
}
/** 页码变化时仅生成对应单页预览文件。 */
watch(
  () => [documentData.value, pageIndex.value],
  () => {
    drawing.value = false
    loadPage().catch((error) => ElMessage.error(`PDF 页面读取失败：${error.message}`))
  }
)
</script>
