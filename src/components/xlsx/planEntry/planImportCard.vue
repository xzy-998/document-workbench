<template>
  <!-- 计划明细导入：解析模板同格式 XLSX 并回填记录，含单元格内嵌附件提取。独立组件。 -->
  <span class="plan-inline">
    <input ref="inputRef" class="file-input" type="file" accept=".xlsx" aria-label="导入采招计划文件" @change="importFile" />
    <el-button type="success" :loading="busy" :disabled="disabled" @click="inputRef.click()">导入模板</el-button>
  </span>
</template>
<script setup>
import { computed, onBeforeUnmount, ref } from 'vue'
import { ElMessage, ElMessageBox } from 'element-plus'
import { formatPlanImportIssues, parsePlanImportFile } from './planImportParser.js'
import { buildSamplePlanConfig } from './planModel.js'
const props = defineProps({
  settings: { type: Object, default: null },
  config: { type: Object, default: null },
  /** 已有记录数，用于导入前确认替换。 */
  recordCount: { type: Number, default: 0 },
})
const emit = defineEmits(['imported'])
const inputRef = ref()
const busy = ref(false)
const disabled = computed(() => Boolean(props.settings) && props.settings.planImport === false)
let importVersion = 0
/** 解析用户选择的导入文件，输出记录与问题列表，由容器统一替换记录状态。 */
const importFile = async (event) => {
  const file = event.target.files[0], version = ++importVersion
  event.target.value = ''
  if (!file || busy.value || disabled.value) return
  try {
    if (props.recordCount > 0) {
      await ElMessageBox.confirm('导入将替换现有计划明细，是否继续？', '导入采购计划', {
        confirmButtonText: '继续导入',
        cancelButtonText: '取消',
        type: 'warning',
      })
    }
  } catch (error) {
    return
  }
  busy.value = true
  try {
    if (version !== importVersion || disabled.value) return
    const embedded = !props.settings || props.settings.planEmbeddedAttachments !== false
    const { rows, issues } = await parsePlanImportFile(file, props.config || buildSamplePlanConfig(), { embedded })
    if (version !== importVersion || disabled.value) return
    if (!rows.length) {
      if (issues.length) ElMessageBox.alert(formatPlanImportIssues(issues), '未解析到计划明细', { confirmButtonText: '知道了', type: 'warning' }).catch(() => {})
      else ElMessage.warning('导入结果不包含计划明细')
      return
    }
    emit('imported', { rows, issues })
  } catch (error) {
    if (version === importVersion) ElMessage.error(`计划明细导入失败：${error.message}`)
  } finally {
    if (version === importVersion) busy.value = false
  }
}
/** 组件关闭后不再交付未完成的解析结果。 */
onBeforeUnmount(() => { importVersion++ })
</script>
