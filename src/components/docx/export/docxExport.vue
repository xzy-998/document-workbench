<template>
  <!-- DOCX 导出操作区：提供原文件、权限标记文件和正文填写文件。 -->
  <div class="action-bar export-bar">
    <el-button v-if="settings.exportOriginal" :disabled="!file" @click="downloadFile(file, fileName)"
      >下载原文件</el-button
    ><el-button v-if="settings.exportMarked" :disabled="!file" :loading="busy" @click="downloadMarked"
      >下载标记文件</el-button
    ><el-button
      v-if="settings.exportEdited"
      type="primary"
      :disabled="!prepared"
      :loading="busy"
      @click="downloadEdited"
      >导出填写后的 DOCX</el-button
    >
  </div>
</template>
<script setup>
import { onBeforeUnmount, onDeactivated, ref, watch } from 'vue'
import { ElMessage } from 'element-plus'
import { downloadFile } from '../../../shared/downloadFile.js'
import { embedRegionsInDocx } from '../../../shared/regions.js'
import { exportEditedDocument } from '../renderer/docxRenderer.js'
const props = defineProps({
  file: Blob,
  fileName: String,
  prepared: Object,
  regions: Array,
  values: Object,
  formats: Object,
  settings: {
    type: Object,
    default: () => ({ exportOriginal: true, exportMarked: true, exportEdited: true }),
  },
})
const busy = ref(false)
let outputVersion = 0
/** 导出包含额外禁用配置的模板标记文件。 */
const downloadMarked = async () => {
  if (busy.value || props.settings.exportFile === false || !props.settings.exportMarked) return
  const version = ++outputVersion
  busy.value = true
  try {
    const file = await embedRegionsInDocx(props.file, props.regions, props.fileName)
    if (version === outputVersion && props.settings.exportFile !== false && props.settings.exportMarked) downloadFile(file, file.name)
  } catch (error) {
    ElMessage.error(error.message)
  } finally {
    busy.value = false
  }
}
/** 将正文填写值和格式写入原 DOCX 并下载。 */
const downloadEdited = async () => {
  if (busy.value || !props.prepared || props.settings.exportFile === false || !props.settings.exportEdited) return
  const version = ++outputVersion, name = props.fileName.replace(/\.docx$/i, '_填写结果.docx')
  busy.value = true
  try {
    const blob = await exportEditedDocument(props.prepared, props.values, props.formats, props.regions)
    if (version === outputVersion && props.settings.exportFile !== false && props.settings.exportEdited) downloadFile(blob, name)
  } catch (error) {
    ElMessage.error(error.message)
  } finally {
    busy.value = false
  }
}
/** 换文件或关闭导出能力后不再下载过期任务结果。 */
watch(() => [props.file, props.settings.exportFile, props.settings.exportMarked, props.settings.exportEdited], () => { outputVersion++ })
/** 停用工作区时丢弃仍在准备的导出结果。 */
onDeactivated(() => { outputVersion++ })
/** 卸载后禁止原异步任务触发下载。 */
onBeforeUnmount(() => { outputVersion++ })
</script>
<style scoped>
.export-bar {
  margin-bottom: 20px;
  padding: 12px 0;
  background: transparent;
  border: 0;
}
</style>
