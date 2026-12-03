<template>
  <!-- PDF 原文件与填写结果导出操作区。 -->
  <span
    ><el-button v-if="settings.exportOriginal" @click="downloadFile(file, fileName)">下载原 PDF</el-button
    ><el-button v-if="settings.exportEdited" type="primary" :loading="busy" @click="downloadEdited"
      >导出填写与标记结果</el-button
    ><template v-if="settings.barcode || settings.watermark"><el-input v-if="settings.barcode" v-model="barcodeText" aria-label="PDF条形码内容" placeholder="条形码内容" style="width: 180px" maxlength="80" /><el-input v-if="settings.watermark" v-model="watermarkText" aria-label="PDF水印文字" placeholder="水印文字" style="width: 160px" maxlength="100" /><el-button :loading="busy" @click="downloadDecorated">导出附加标记 PDF</el-button></template></span
  >
</template>
<script setup>
import { onBeforeUnmount, onDeactivated, ref, watch } from 'vue'
import { ElMessage } from 'element-plus'
import { downloadFile } from '../../../shared/downloadFile.js'
import { exportPdfDocument } from '../pdfModel.js'
const props = defineProps({
  file: Blob,
  fileName: String,
  bytes: ArrayBuffer,
  fields: Array,
  values: Object,
  regions: Array,
  settings: { type: Object, default: () => ({ exportOriginal: true, exportEdited: true }) },
})
const busy = ref(false)
const barcodeText = ref(''), watermarkText = ref('')
let controller
let outputVersion = 0
/** 保存本次填写与权限配置，保持原始 PDF 内容不变。 */
const downloadEdited = async () => {
  if (busy.value || props.settings.exportFile === false || !props.settings.exportEdited) return
  busy.value = true
  const version = outputVersion, source = props.file, name = props.fileName.replace(/\.pdf$/i, '_填写结果.pdf')
  try {
    const result = await exportPdfDocument(props.bytes, props.fields, props.values, props.regions)
    if (version === outputVersion && source === props.file && props.settings.exportFile !== false && props.settings.exportEdited) downloadFile(result, name)
  } catch (error) {
    ElMessage.error(error.message)
  } finally {
    busy.value = false
  }
}
/** 附加内容单独导出，普通填写结果不会自动增加水印或条形码。 */
const downloadDecorated = async () => {
  if (busy.value || props.settings.exportFile === false || (!props.settings.barcode && !props.settings.watermark)) return
  busy.value = true; controller = new AbortController()
  try {
    const { decoratePdf } = await import('../documentOutput/pdfDecoration.js')
    const source = await exportPdfDocument(props.bytes, props.fields, props.values, props.regions)
    const result = await decoratePdf(source, { barcodeEnabled: props.settings.barcode, barcodeText: barcodeText.value, watermarkEnabled: props.settings.watermark, watermarkText: watermarkText.value, signal: controller.signal })
    controller.signal.throwIfAborted()
    downloadFile(result, props.fileName.replace(/\.pdf$/i, '_附加标记.pdf'))
  } catch (error) { if (!controller.signal.aborted) ElMessage.error(error.message) }
  finally { busy.value = false }
}
/** 文件或输出能力变化时丢弃尚未完成的附加标记结果。 */
watch(() => [props.file, props.settings.exportFile, props.settings.exportEdited, props.settings.barcode, props.settings.watermark], () => { outputVersion++; controller?.abort() })
/** 卸载时停止本组件的输出任务。 */
onBeforeUnmount(() => { outputVersion++; controller?.abort() })
/** 切换工作区时停止附加标记任务。 */
onDeactivated(() => { outputVersion++; controller?.abort() })
</script>
