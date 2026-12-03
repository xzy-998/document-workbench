<template>
  <!-- 完整工作簿导出区。 -->
  <el-button type="primary" :loading="busy" @click="downloadWorkbook">导出 XLSX</el-button>
</template>
<script setup>
import { onBeforeUnmount, onDeactivated, ref, watch } from 'vue'
import { ElMessage } from 'element-plus'
import { exportWorkbook } from '../sheetModel.js'
import { downloadFile } from '../../../shared/downloadFile.js'
const props = defineProps({ workbook: Object, regions: Array, fileName: String, settings: { type: Object, default: () => ({}) } })
const busy = ref(false)
let outputVersion = 0
/** 下载包含样式、合并、公式和权限配置的完整工作簿。 */
const downloadWorkbook = async () => {
  if (busy.value || props.settings.exportFile === false) return
  const version = ++outputVersion, name = props.fileName.replace(/\.xlsx$/i, '_填写结果.xlsx')
  busy.value = true
  try {
    const file = await exportWorkbook(props.workbook, props.regions)
    if (version === outputVersion && props.settings.exportFile !== false) downloadFile(file, name)
  } catch (error) {
    ElMessage.error(error.message)
  } finally {
    busy.value = false
  }
}
/** 工作簿或导出能力变化时丢弃过期结果。 */
watch(() => [props.workbook, props.settings.exportFile], () => { outputVersion++ })
/** 离开工作区时不继续触发下载。 */
onDeactivated(() => { outputVersion++ })
/** 卸载后不交付仍在准备的下载。 */
onBeforeUnmount(() => { outputVersion++ })
</script>
