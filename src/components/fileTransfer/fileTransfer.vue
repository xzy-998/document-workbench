<template>
  <section class="section-card">
    <!-- 文件服务地址和行为控制区。 -->
    <div class="section-title"><div><h3>后端文件上传与文件流下载</h3><p>原 Node 服务功能：上传后返回原文件流，下载对应格式的示例文件</p></div></div>
    <div class="section-content">
      <el-form label-position="top"><el-form-item label="文件服务地址"><el-input v-model="endpoint" aria-label="文件服务地址" /></el-form-item></el-form>
      <p class="feature-note">本地启动命令：npm run server。默认地址通过开发服务转发；也可填写 http://127.0.0.1:3001。上传只做内存回传，文件不落盘。</p>
      <div class="switch-grid"><label><span>上传后自动下载返回文件</span><el-switch v-model="autoDownload" :disabled="settings.serviceAutoDownload === false" aria-label="上传后自动下载返回文件" /></label><label><span>校验上传与回传字节一致</span><el-switch v-model="verifyBytes" :disabled="settings.serviceVerifyBytes === false" aria-label="校验上传与回传字节一致" /></label></div>
      <div class="action-bar"><el-button v-if="settings.serverHealth !== false" :loading="busy" @click="checkService">检查文件服务</el-button><el-button v-if="settings.serverDownload" :loading="busy" @click="downloadExample">服务下载 {{ format.toUpperCase() }} 示例</el-button></div>
      <!-- 当前工作区与单独选中文件的上传操作区。 -->
      <div v-if="settings.serverUpload" class="action-bar"><el-button :loading="busy" :disabled="!hasFile" @click="uploadWorkspace">上传当前工作区文件</el-button><fileImport :extension="`.${format}`" label="选择上传文件" @selected="selectedFile = $event" /><span class="inline-status">{{ selectedFile?.name }}</span><el-button :loading="busy" :disabled="!selectedFile" @click="uploadSelected">上传选中文件</el-button></div>
      <p v-if="message" class="feature-note" role="status">{{ message }}</p>
      <p v-if="errorMessage" class="error-message" role="alert">{{ errorMessage }}</p>
      <!-- 回传结果可明确下载或载入，不自动覆盖当前工作区。 -->
      <div v-if="received" class="action-bar"><span class="inline-status">{{ received.name }} · {{ received.file.size }} 字节</span><el-button v-if="settings.exportFile" @click="downloadReceived">下载返回文件</el-button><el-button v-if="settings.serviceReceive !== false" type="primary" @click="receiveDocument">返回文件载入工作区</el-button></div>
    </div>
  </section>
</template>
<script setup>
import { defineAsyncComponent, onBeforeUnmount, onDeactivated, ref, watch } from 'vue'
import { downloadFile } from '../../shared/downloadFile.js'
import { requestFileService, readServiceFile, compareFileBytes } from './fileTransfer.js'
const fileImport = defineAsyncComponent(() => import('../fileImport/fileImport.vue'))
const props = defineProps({ format: { type: String, required: true }, settings: { type: Object, required: true }, hasFile: Boolean, getFile: Function })
const emit = defineEmits(['received'])
const endpoint = ref('/document-api'), selectedFile = ref(null), received = ref(null), busy = ref(false), message = ref(''), errorMessage = ref(''), autoDownload = ref(true), verifyBytes = ref(true)
let controller
/** 统一请求状态清理，服务不可用时保留工作区文件并显示明确错误。 */
const runOperation = async (operation) => {
  if (busy.value || props.settings.fileService === false) return
  controller = new AbortController()
  busy.value = true
  errorMessage.value = ''
  message.value = ''
  try {
    if (!endpoint.value.trim()) throw new Error('请填写文件服务地址')
    await operation(endpoint.value.trim().replace(/\/$/, ''))
  } catch (error) { if (!controller.signal.aborted) errorMessage.value = `文件服务操作失败：${error.message}` } finally { busy.value = false }
}
/** 用户主动检查服务，组件挂载时不发出自动请求。 */
const checkService = () => runOperation(async (base) => { if (props.settings.serverHealth === false) return; const response = await requestFileService(`${base}/health`, { signal: controller.signal }), result = await response.json(); if (result.status !== 'ready') throw new Error('服务未就绪'); message.value = '文件服务已连接，支持 DOCX、XLSX、PDF' })
/** 下载当前格式的真实示例，读取响应文件名后保存并保留载入入口。 */
const downloadExample = () => runOperation(async (base) => {
  if (!props.settings.serverDownload) return
  const result = await readServiceFile(await requestFileService(`${base}/file?format=${props.format}`, { signal: controller.signal }), props.format)
  controller.signal.throwIfAborted(); received.value = result
  // 总下载开关关闭时仍可读取服务文件并载入，避免绕过调用方的能力设置。
  if (props.settings.exportFile) downloadFile(received.value.file, received.value.name)
  message.value = '服务文件流读取成功'
})
/** 上传实际文件流，根据开关校验返回数据并决定是否自动下载。 */
const uploadFile = async (base, document) => {
  if (!props.settings.serverUpload) return
  controller.signal.throwIfAborted()
  if (!(document.file instanceof Blob) || !document.file.size) throw new Error('请选择非空文件')
  if (document.file.size > 20 * 1024 * 1024) throw new Error('上传文件不能超过 20 MB')
  const body = new FormData()
  body.append('file', document.file, document.name)
  const result = await readServiceFile(await requestFileService(`${base}/upload`, { method: 'POST', body, signal: controller.signal }), props.format)
  if (props.settings.serviceVerifyBytes !== false && verifyBytes.value && !(await compareFileBytes(document.file, result.file))) throw new Error('回传内容与上传文件不一致')
  controller.signal.throwIfAborted()
  received.value = result
  message.value = props.settings.serviceVerifyBytes !== false && verifyBytes.value ? '上传并回传成功，文件字节完全一致' : '上传并回传成功'
  // 上传自动下载同样受工作台总下载开关控制。
  if (props.settings.serviceAutoDownload !== false && autoDownload.value && props.settings.exportFile) downloadFile(result.file, result.name)
}
/** 点击上传时才导出最新工作区数据，避免传输过期的原文件。 */
const uploadWorkspace = () => runOperation(async (base) => { if (!props.hasFile || !props.getFile) throw new Error('当前工作区没有文件'); await uploadFile(base, await props.getFile()) })
/** 上传单独选择的同格式文件，不影响当前工作区的编辑状态。 */
const uploadSelected = () => runOperation(async (base) => { if (!selectedFile.value) throw new Error('请先选择上传文件'); await uploadFile(base, { file: selectedFile.value, name: selectedFile.value.name }) })
/** 回传文件下载仍由当前文件服务和导出能力共同控制。 */
const downloadReceived = () => { if (props.settings.fileService !== false && props.settings.exportFile && received.value) downloadFile(received.value.file, received.value.name) }
/** 只有明确开启回传载入能力时才向父工作区交付文件。 */
const receiveDocument = () => { if (props.settings.fileService !== false && props.settings.serviceReceive !== false && received.value) emit('received', received.value) }
/** 关闭服务入口或传输能力后立即取消本组件请求。 */
watch(() => [props.settings.enabled, props.settings.fileService, props.settings.serverHealth, props.settings.serverUpload, props.settings.serverDownload], () => { if (busy.value) controller?.abort() })
/** 离开当前工作区时停止服务请求，避免后台交付。 */
onDeactivated(() => controller?.abort())
/** 只清理当前实例发起的请求。 */
onBeforeUnmount(() => controller?.abort())
</script>
