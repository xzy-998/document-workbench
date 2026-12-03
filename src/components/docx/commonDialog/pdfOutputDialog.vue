<template>
  <el-dialog v-model="visible" title="DOCX 转 PDF" width="760px" :close-on-click-modal="false" @close="cancelTask">
    <!-- 输出参数区：转换使用打开弹窗时的已填写文件快照。 -->
    <p class="feature-note">{{ fileName }}。浏览器按页面渲染为 PDF；已完成结果保留到释放缓存或更换正文。</p>
    <el-form label-position="top">
      <el-form-item v-if="settings.batchPdf" label="生成份数"><el-input-number v-model="count" :min="1" :max="100" :disabled="busy" /></el-form-item>
      <el-form-item v-if="settings.barcode" label="每页条形码内容（Code 128 B）"><el-input v-model="barcodeText" :disabled="busy" maxlength="80" placeholder="填写完整合同编号" /></el-form-item>
      <el-form-item v-if="settings.watermark" label="水印文字"><el-input v-model="watermarkText" :disabled="busy" maxlength="100" placeholder="填写需要显示的水印" /></el-form-item>
    </el-form>
    <!-- 任务状态与取消区：失败和取消不清除已经完成的结果。 -->
    <div class="action-bar"><el-button type="primary" :disabled="busy || !settings.convertPdf || !settings.exportFile" @click="generateFiles">生成 PDF</el-button><el-button v-if="busy" @click="cancelTask">取消任务</el-button><el-button :disabled="busy || !files.length" @click="releaseFiles">释放结果缓存</el-button></div>
    <el-progress :percentage="progress" />
    <p role="status">{{ status }} · 缓存 {{ (cacheBytes / 1024 / 1024).toFixed(1) }} MB / 128 MB</p>
    <p v-if="errorMessage" class="error-message" role="alert">{{ errorMessage }}</p>
    <!-- 已完成文件下载区。 -->
    <div v-for="item in files" :key="item.name" class="result-row"><span>{{ item.name }} · {{ Math.ceil(item.blob.size / 1024) }} KB</span><el-button :disabled="!settings.exportFile || !settings.convertPdf" @click="downloadResult(item)">下载</el-button></div>
    <el-button v-if="settings.batchPdf && files.length" :disabled="busy || !settings.exportFile || !settings.convertPdf" @click="downloadZip">下载全部 ZIP</el-button>
  </el-dialog>
</template>
<script setup>
import { computed, markRaw, onBeforeUnmount, onDeactivated, ref, watch } from 'vue'
import { downloadFile } from '../../../shared/downloadFile.js'
import { convertDocxToPdf } from '../../pdf/documentOutput/docxToPdf.js'
import { decoratePdf } from '../../pdf/documentOutput/pdfDecoration.js'
import { createPdfBatchZip, getPdfMemoryStatus, runSequentialPdfBatch } from '../../pdf/documentOutput/pdfBatch.js'
const props = defineProps({ settings: { type: Object, required: true } })
const visible = ref(false), source = ref(null), fileName = ref(''), count = ref(1)
const barcodeText = ref(''), watermarkText = ref(''), busy = ref(false), files = ref([]), progress = ref(0), status = ref('尚未开始'), errorMessage = ref('')
let controller, sourceIdentity, sourceRevision
/** 统计仅属于当前弹窗的已完成文件缓存。 */
const cacheBytes = computed(() => files.value.reduce((sum, item) => sum + item.blob.size, 0))
/** 先接收正文快照，正文没有变化时保留已有转换结果。 */
const setSource = ({ file, name, identity, revision }) => {
  if (busy.value) cancelTask()
  if (identity !== sourceIdentity || revision !== sourceRevision) { files.value = []; progress.value = 0; status.value = '尚未开始'; errorMessage.value = '' }
  source.value = markRaw(file); fileName.value = name; sourceIdentity = identity; sourceRevision = revision
}
/** 在父级赋值完成后显示弹窗。 */
const open = () => { visible.value = true }
/** 停止尚未完成的转换或打包，已经交付的结果继续保留。 */
const cancelTask = () => { controller?.abort(new DOMException('任务已取消', 'AbortError')) }
/** 仅在任务停止后释放当前弹窗文件，不影响文档工作区。 */
const releaseFiles = () => { if (busy.value) return; files.value = []; status.value = '结果缓存已释放'; progress.value = 0 }
/** 串行生成指定份数，逐页检查取消与内存，关闭能力后不继续交付。 */
const generateFiles = async () => {
  if (busy.value || !source.value || !props.settings.exportFile || !props.settings.convertPdf) return
  busy.value = true; errorMessage.value = ''; controller = new AbortController()
  const signal = controller.signal, total = props.settings.batchPdf ? count.value : 1
  const options = { barcodeEnabled: props.settings.barcode, barcodeText: barcodeText.value, watermarkEnabled: props.settings.watermark, watermarkText: watermarkText.value, signal }
  try {
    if (options.barcodeEnabled) { const { encodeCode128 } = await import('../../pdf/documentOutput/pdfBarcode.js'); encodeCode128(options.barcodeText.trim()) }
    if (options.watermarkEnabled && !options.watermarkText.trim()) throw new Error('请填写水印文字')
    await runSequentialPdfBatch({
      count: total, startAt: 0, signal,
      /** 每份开始前检查缓存与取消状态。 */
      checkpoint: async () => { const memory = getPdfMemoryStatus(cacheBytes.value); if (memory.pauseReason) throw new Error(memory.pauseReason) },
      /** 复用当前填写文件，按份转换并报告真实页进度。 */
      convert: async (index) => {
        status.value = `正在生成第 ${index}/${total} 份`
        const pdf = await convertDocxToPdf(source.value, { signal, onProgress: (done, pages) => { progress.value = Math.min(99, Math.floor(((index - 1) + (pages ? done / pages : 0)) / total * 100)) } })
        return decoratePdf(pdf, options)
      },
      /** 完成项一份一份交付，超过缓存上限不再接收新文件。 */
      onComplete: (_index, blob) => {
        signal.throwIfAborted()
        const memory = getPdfMemoryStatus(cacheBytes.value + blob.size)
        if (memory.pauseReason) throw new Error(memory.pauseReason)
        const name = `${fileName.value.replace(/\.docx$/i, '')}_${files.value.length + 1}.pdf`
        files.value = [...files.value, { name, blob: markRaw(blob) }]
      },
    })
    progress.value = 100; status.value = `已完成 ${total} 份`
  } catch (error) { if (signal.aborted) status.value = '已取消，完成结果已保留'; else { errorMessage.value = error.message; status.value = '生成停止，完成结果已保留' } }
  finally { busy.value = false }
}
/** 单份下载在点击时再次验证输出能力。 */
const downloadResult = (item) => { if (props.settings.exportFile && props.settings.convertPdf) downloadFile(item.blob, item.name) }
/** 在受控内存预算内顺序打包，不重新执行文档转换。 */
const downloadZip = async () => {
  if (busy.value || !props.settings.batchPdf || !props.settings.exportFile || !props.settings.convertPdf) return
  busy.value = true; errorMessage.value = ''; controller = new AbortController()
  try {
    const file = await createPdfBatchZip(files.value, controller.signal, value => { progress.value = value; status.value = '正在打包 ZIP' })
    controller.signal.throwIfAborted()
    downloadFile(file, `${fileName.value.replace(/\.docx$/i, '')}_PDF.zip`); status.value = 'ZIP 已生成'
  } catch (error) { if (controller.signal.aborted) status.value = '打包已取消'; else errorMessage.value = error.message }
  finally { busy.value = false }
}
/** 输出配置改变时取消当前任务，避免继续使用已经关闭的能力。 */
watch(() => [props.settings.enabled, props.settings.exportFile, props.settings.convertPdf, props.settings.batchPdf, props.settings.barcode, props.settings.watermark], () => { if (busy.value) cancelTask() })
/** 卸载时取消本弹窗任务并释放结果引用。 */
onBeforeUnmount(() => { cancelTask(); files.value = [] })
/** 离开工作区时停止后台转换，已经完成的结果继续保留。 */
onDeactivated(cancelTask)
defineExpose({ setSource, open })
</script>
<style scoped>
.result-row { display: flex; align-items: center; justify-content: space-between; padding: 10px 0; border-top: 1px solid var(--border-color); }
.result-row span { overflow-wrap: anywhere; margin-right: 12px; }
</style>
