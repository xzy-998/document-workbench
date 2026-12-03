<template>
  <!-- 审批导出：把计划记录生成与导入模板同格式的文件，附件以内嵌 OLE 对象写回，可直接二次导入。独立组件。 -->
  <span class="plan-inline">
    <el-button type="primary" plain :loading="busy" :disabled="disabled" @click="exportRecords">审批导出</el-button>
  </span>
</template>
<script setup>
import { computed, ref } from 'vue'
import { ElMessage } from 'element-plus'
import { downloadFile } from '../../../shared/downloadFile.js'
import { buildPlanImportCellValues, createPlanImportFormatBlob } from './planImportExport.js'
import { buildSamplePlanConfig } from './planModel.js'
const props = defineProps({
  settings: { type: Object, default: null },
  config: { type: Object, default: null },
  /** 计划记录数组，字段为表单存储格式，附件在 其他信息_附件。 */
  records: { type: Array, default: () => [] },
})
const emit = defineEmits(['exported'])
const busy = ref(false)
const disabled = computed(() => Boolean(props.settings) && (props.settings.planExport === false || props.settings.exportFile === false))
/** 将记录转换为单元格展示值并连同附件生成导出文件。 */
const exportRecords = async () => {
  if (busy.value || disabled.value) return
  if (!props.records.length) { ElMessage.warning('暂无可导出的计划信息'); return }
  const settings = props.settings, records = props.records
  busy.value = true
  try {
    const config = props.config || buildSamplePlanConfig()
    const data = records.map((row) => {
      const files = Array.isArray(row.其他信息_附件) ? row.其他信息_附件 : []
      return {
        cells: buildPlanImportCellValues(row, config),
        files: files.map(file => ({ name: file.name, bytes: file.bytes })).filter(file => file.bytes?.length),
      }
    })
    const embedded = !settings || settings.planEmbeddedAttachments !== false
    const blob = await createPlanImportFormatBlob(data, config, { embedded })
    if (settings === props.settings && disabled.value) return
    downloadFile(blob, '采招计划录入.xlsx')
    emit('exported', blob)
    const attachmentCount = data.reduce((sum, record) => sum + record.files.length, 0)
    ElMessage.success(`已导出 ${data.length} 条计划${attachmentCount ? `（含 ${attachmentCount} 个内嵌附件）` : ''}`)
  } catch (error) {
    ElMessage.error(`计划信息导出失败：${error.message}`)
  } finally {
    busy.value = false
  }
}
</script>
