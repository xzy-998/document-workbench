<template>
  <div v-show="settings.enabled">
    <!-- DOCX 文件选择与创建方式切换区。 -->
    <section class="section-card">
      <div class="action-bar">
        <fileImport
          v-if="settings.importFile"
          extension=".docx"
          label="导入 DOCX"
          :loading="busy"
          @selected="setDocument({ file: $event, name: $event.name })"
        />
        <template v-for="option in creationOptions" :key="option.key"><el-button v-if="settings[option.key]" :type="creationMode === option.key ? 'primary' : 'default'" plain @click="toggleCreation(option.key)">{{ option.label }}</el-button></template>
        <el-button v-if="settings.fileService" @click="toggleTransfer">文件服务示例</el-button>
        <el-button v-if="settings.convertPdf && file" :loading="outputLoading" @click="openPdfOutput">转换与批量 PDF</el-button>
        <span class="inline-status">{{ fileName || '尚未选择文件' }}</span>
      </div>
    </section>
    <!-- 创建功能按需加载，收起和切换时保留各自配置。 -->
    <docxGenerator :settings="settings" v-if="creationVisited.generator" v-show="settings.generator && creationMode === 'generator'" :export-enabled="settings.exportFile" @generated="setDocument" />
    <templateFill :settings="settings" v-if="creationVisited.templater" v-show="settings.templater && creationMode === 'templater'" @generated="setDocument" />
    <scheduleGenerator :settings="settings" v-if="creationVisited.schedule" v-show="settings.schedule && creationMode === 'schedule'" :export-enabled="settings.exportFile" @generated="setDocument" />
    <reportTemplate :settings="settings" v-if="creationVisited.reportTemplate" v-show="settings.reportTemplate && creationMode === 'reportTemplate'" :export-enabled="settings.exportFile" @generated="setDocument" />
    <wordStructure :settings="settings" v-if="creationVisited.wordStructure" v-show="settings.wordStructure && creationMode === 'wordStructure'" :export-enabled="settings.exportFile" @generated="setDocument" />
    <contractTemplate :settings="settings" v-if="creationVisited.contractTemplate" v-show="settings.contractTemplate && creationMode === 'contractTemplate'" @generated="setDocument" />
    <fileTransfer v-if="transferVisited" v-show="transferVisible && settings.fileService" format="docx" :settings="settings" :has-file="Boolean(file)" :get-file="getTransferFile" @received="setDocument" />
    <template v-if="file">
      <docxExport
        v-if="settings.exportFile"
        :file="file"
        :file-name="fileName"
        :prepared="prepared"
        :regions="regions"
        :values="values"
        :formats="formats"
        :settings="settings"
      />
      <regionMarker
        v-if="settings.marking"
        :file="file"
        v-model:regions="regions"
        :show-list="settings.regionList"
        :settings="settings"
      />
      <signingArea
        v-if="settings.signingArea"
        :file="file"
        :file-name="fileName"
        :settings="settings"
        @generated="setDocument"
      />
      <bodyEditor
        v-show="settings.editing"
        :file="file"
        :regions="regions"
        :settings="settings"
        v-model:values="values"
        v-model:formats="formats"
        @ready="prepared = $event"
        @preview="previewHtml = $event"
        @scroll="scrollPosition = $event"
      />
      <docxPreview
        v-if="settings.preview"
        :html="previewHtml"
        :scroll-position="scrollPosition"
        :scroll-sync="settings.scrollSync"
      />
    </template>
    <el-empty v-else description="导入模板，或生成示例文档开始使用" />
    <component :is="outputComponent" v-if="outputComponent" :ref="setOutputInstance" :settings="settings" />
  </div>
</template>
<script setup>
import { computed, defineAsyncComponent, markRaw, ref, watch } from 'vue'
import { ElMessage } from 'element-plus'
import { readRegionsFromDocx, embedRegionsInDocx } from '../../shared/regions.js'
import { exportEditedDocument } from './renderer/docxRenderer.js'
import { isFeatureEnabled } from '../controlPanel/featureSettings.js'
import { createDocxOptions } from './workbenchOptions.js'
const fileImport = defineAsyncComponent(() => import('../fileImport/fileImport.vue'))
const docxGenerator = defineAsyncComponent(() => import('./generator/docxGenerator.vue'))
const templateFill = defineAsyncComponent(() => import('./templateFill/templateFill.vue'))
const scheduleGenerator = defineAsyncComponent(() => import('./scheduleGenerator/scheduleGenerator.vue'))
const reportTemplate = defineAsyncComponent(() => import('./reportTemplate/reportTemplate.vue'))
const wordStructure = defineAsyncComponent(() => import('./wordStructure/wordStructure.vue'))
const contractTemplate = defineAsyncComponent(() => import('./contractTemplate/contractTemplate.vue'))
const signingArea = defineAsyncComponent(() => import('./signingArea/signingArea.vue'))
const fileTransfer = defineAsyncComponent(() => import('../fileTransfer/fileTransfer.vue'))
const regionMarker = defineAsyncComponent(() => import('./regionMarker/regionMarker.vue'))
const bodyEditor = defineAsyncComponent(() => import('./bodyEditor/bodyEditor.vue'))
const docxPreview = defineAsyncComponent(() => import('./preview/docxPreview.vue'))
const docxExport = defineAsyncComponent(() => import('./export/docxExport.vue'))
const props = defineProps({
  settings: { type: Object, default: () => ({}) },
  sourceFile: Blob,
  sourceName: { type: String, default: '合同模板.docx' },
})
const emit = defineEmits(['document-change'])
/** 补齐调用方未设置的能力开关，让组件可以单独使用。 */
const settings = computed(() => { const options = { ...createDocxOptions(), ...props.settings }; return Object.fromEntries(Object.keys(options).map(key => [key, isFeatureEnabled('docx', options, key)])) })
const file = ref(null),
  fileName = ref(''),
  regions = ref([]),
  values = ref({}),
  formats = ref({}),
  prepared = ref(null),
  previewHtml = ref(''),
  scrollPosition = ref(0),
  busy = ref(false),
  creationMode = ref('generator'),
  transferVisible = ref(false),
  transferVisited = ref(false)
const creationVisited = ref({ generator: settings.value.generator })
// 创建方式映射：每个 key 同时对应独立组件与控制面板开关。
const creationOptions = [{ key: 'generator', label: '文档生成配置' }, { key: 'templater', label: '模板变量填充' }, { key: 'schedule', label: '原排班表示例' }, { key: 'reportTemplate', label: '原报告模板' }, { key: 'wordStructure', label: 'Word 正误对照' }, { key: 'contractTemplate', label: '合同模板库' }]
/** 创建组件首次访问才挂载，重复点击收起，并保留已访问组件的输入状态。 */
const toggleCreation = (key) => { creationVisited.value[key] = true; creationMode.value = creationMode.value === key ? '' : key }
/** 文件服务首次打开时才加载组件，之后收起只隐藏。 */
const toggleTransfer = () => { transferVisited.value = true; transferVisible.value = !transferVisible.value }
/** 上传时生成最新的填写结果及权限元数据，不上传过期原文。 */
const getTransferFile = async () => {
  if (!file.value) throw new Error('当前没有 DOCX 文件')
  const source = file.value, name = fileName.value
  // 编辑器已准备好时包含实际填写和格式；尚未准备好时只有原文件和权限数据。
  const document = prepared.value ? await exportEditedDocument(prepared.value, values.value, formats.value, regions.value) : await embedRegionsInDocx(file.value, regions.value, fileName.value)
  if (source !== file.value) throw new Error('文件已更换，请重新执行输出')
  return { file: document, name }
}
const outputComponent = ref(null), outputLoading = ref(false)
let outputInstance, resolveOutputInstance
/** 弹窗真实挂载后交付实例，nextTick 不作为异步组件加载凭据。 */
const setOutputInstance = (instance) => { outputInstance = instance; if (instance && resolveOutputInstance) { resolveOutputInstance(instance); resolveOutputInstance = null } }
/** 首次使用时加载 PDF 弹窗，先传入填写快照再打开。 */
const openPdfOutput = async () => {
  if (outputLoading.value || !settings.value.convertPdf || !settings.value.exportFile) return
  outputLoading.value = true
  try {
    const identity = file.value, revision = JSON.stringify({ values: values.value, formats: formats.value, regions: regions.value })
    const document = await getTransferFile()
    if (!settings.value.convertPdf || !settings.value.exportFile) return
    if (!outputInstance) {
      const module = await import('./commonDialog/pdfOutputDialog.vue')
      const mounted = new Promise(resolve => { resolveOutputInstance = resolve })
      outputComponent.value = markRaw(module.default)
      await mounted
    }
    if (!settings.value.convertPdf || !settings.value.exportFile) return
    if (identity !== file.value || revision !== JSON.stringify({ values: values.value, formats: formats.value, regions: regions.value })) throw new Error('正文已变化，请重新打开转换')
    outputInstance.setSource({ ...document, identity, revision })
    outputInstance.open()
  } catch (error) { ElMessage.error(`PDF 输出准备失败：${error.message}`) }
  finally { outputLoading.value = false }
}
let loadVersion = 0
/** 统一接收导入与生成的文件，权限元数据只由当前工作区读取一次。 */
const setDocument = async (document) => {
  const version = ++loadVersion
  busy.value = true
  try {
    const loadedRegions = await readRegionsFromDocx(document.file)
    if (version !== loadVersion) return
    prepared.value = null
    values.value = {}
    formats.value = {}
    previewHtml.value = ''
    scrollPosition.value = 0
    fileName.value = document.name
    regions.value = loadedRegions
    file.value = markRaw(document.file)
    creationMode.value = ''
    emit('document-change', { file: file.value, name: fileName.value, regions: regions.value })
  } catch (error) {
    ElMessage.error(error.message)
  } finally {
    if (version === loadVersion) busy.value = false
  }
}
/** 调用方提供源文件时直接载入，支持脱离演示页面单独集成。 */
watch(
  () => props.sourceFile,
  (source) => {
    if (source) setDocument({ file: source, name: props.sourceName })
  },
  { immediate: true }
)
</script>
