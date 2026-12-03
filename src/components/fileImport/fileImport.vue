<template>
  <!-- 可独立使用的本地文件导入入口，仅读取选中的明确格式。 -->
  <span
    ><input
      ref="inputRef"
      class="file-input"
      type="file"
      :accept="extension"
      :aria-label="label"
      @change="selectFile"
    /><el-button type="primary" :loading="loading || validating" @click="inputRef.click()">{{ label }}</el-button></span
  >
</template>
<script setup>
import { onBeforeUnmount, ref } from 'vue'
import { validateDocumentFile } from '../../shared/fileValidation.js'
import { ElMessage } from 'element-plus'
const props = defineProps({
  extension: { type: String, required: true },
  label: { type: String, default: '导入文件' },
  loading: Boolean,
})
const emit = defineEmits(['selected'])
const inputRef = ref(), validating = ref(false)
let selectionVersion = 0
/** 校验文件内容标识、大小和后缀，实际解析仍由所属工作区执行。 */
const selectFile = async (event) => {
  const file = event.target.files[0], version = ++selectionVersion
  event.target.value = ''
  if (!file || props.loading) return
  validating.value = true
  try {
    await validateDocumentFile(file, { format: props.extension.slice(1).toLowerCase(), inspectPackage: false })
    if (version === selectionVersion) emit('selected', file)
  } catch (error) { if (version === selectionVersion) ElMessage.error(error.message) }
  finally { if (version === selectionVersion) validating.value = false }
}
/** 入口关闭后不再交付尚未完成的文件选择结果。 */
onBeforeUnmount(() => { selectionVersion++ })
</script>
