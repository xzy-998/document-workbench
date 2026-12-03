<template>
  <!-- 导出模板：生成与导入解析同格式的采购计划导入模版。独立组件，可脱离容器使用。 -->
  <span class="plan-inline">
    <el-button :loading="busy" :disabled="disabled" @click="downloadTemplate">导出模板</el-button>
  </span>
</template>
<script setup>
import { computed, ref } from 'vue'
import { ElMessage } from 'element-plus'
import { downloadFile } from '../../../shared/downloadFile.js'
import { createPlanImportTemplateBlob } from './planImportTemplate.js'
import { buildSamplePlanConfig } from './planModel.js'
const props = defineProps({
  settings: { type: Object, default: null },
  /** 独立使用时允许调用方传入自定义配置。 */
  config: { type: Object, default: null },
})
const busy = ref(false)
/** 模板下载受导出能力约束；开关关闭或导出关闭时按钮禁用。 */
const disabled = computed(() => Boolean(props.settings) && (props.settings.planTemplateDownload === false || props.settings.exportFile === false))
/** 生成含下拉校验、填写说明与参考副表的模板文件并下载。 */
const downloadTemplate = async () => {
  if (busy.value || disabled.value) return
  const settings = props.settings
  busy.value = true
  try {
    const blob = await createPlanImportTemplateBlob(props.config || buildSamplePlanConfig())
    if (settings === props.settings && (disabled.value)) return
    downloadFile(blob, '采购计划录入导入模版.xlsx')
    ElMessage.success('导入模板已生成')
  } catch (error) {
    ElMessage.error(`模板生成失败：${error.message}`)
  } finally {
    busy.value = false
  }
}
</script>
