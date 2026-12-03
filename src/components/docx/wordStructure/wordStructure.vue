<template>
  <section class="section-card">
    <!-- 原 MicrosoftDocx 错误原因与正确用法对照区。 -->
    <div class="section-title"><div><h3>Word 正误结构对照</h3><p>原“下载 DOCX - 错误”入口的可操作说明</p></div></div>
    <div class="section-content">
      <p class="feature-note">文字运行必须放在段落中。原错误示例将 TextRun 直接放在正文根节点，可能导致 Word 提示修复或内容缺失。</p>
      <pre class="structure-code">// 原错误写法
sections: [{ children: [new TextRun('错误示范')] }]

// 正确写法
sections: [{ children: [
  new Paragraph({ children: [new TextRun('正确示范')] })
] }]</pre>
      <!-- 正确示例、文件结构检查和错误复现开关区。 -->
      <div class="action-bar"><el-button v-if="!settings || settings.structureCorrect" type="primary" :loading="busy" @click="createCorrect(false)">生成正确示例并载入</el-button><el-button v-if="exportEnabled && (!settings || settings.structureCorrect)" :loading="busy" @click="createCorrect(true)">下载正确示例</el-button><input ref="inputRef" class="file-input" type="file" accept=".docx" @change="inspectFile" /><el-button v-if="!settings || settings.structureInspect" @click="inputRef.click()">检查 DOCX 正文结构</el-button></div>
      <p v-if="report" class="feature-note" role="status">{{ report }}。此检查仅识别正文根节点的非法文字运行。</p>
      <label v-if="exportEnabled && (!settings || settings.structureBroken)" class="error-toggle"><span>开启历史错误样本下载</span><el-switch v-model="errorEnabled" aria-label="开启历史错误样本下载" /></label>
      <div v-if="errorEnabled && exportEnabled && (!settings || settings.structureBroken)"><p class="error-message">错误样本用于复现问题，不会载入正常编辑区。下载后 Word 可能提示修复。</p><el-button :loading="busy" @click="downloadBroken">下载历史错误 DOCX</el-button></div>
    </div>
  </section>
</template>
<script setup>
import { ref } from 'vue'
import { ElMessage } from 'element-plus'
import { createStructureExample, inspectDocumentStructure } from './wordStructure.js'
import { downloadFile } from '../../../shared/downloadFile.js'
const emit = defineEmits(['generated'])
const props = defineProps({ settings: { type: Object, default: null }, exportEnabled: { type: Boolean, default: true } })
const inputRef = ref(), busy = ref(false), errorEnabled = ref(false), report = ref('')
/** 显示结构检查的实际结果，不承诺完整 Office 兼容性。 */
const showResult = async (file) => {
  const result = await inspectDocumentStructure(file)
  report.value = result.invalidRuns ? `检测到 ${result.invalidRuns} 个直接位于正文根节点的文字运行` : '未检测到直接位于正文根节点的文字运行'
}
/** 正确文件支持直接下载和载入，采用和旧示例相同的表格后段落结构。 */
const createCorrect = async (download) => {
  if (busy.value || (download && !props.exportEnabled) || (props.settings && (!props.settings.structureCorrect || (download && !props.settings.exportFile)))) return
  const settings = props.settings
  busy.value = true
  try {
    const file = await createStructureExample('correct'), name = 'Word正确结构示例.docx'
    await showResult(file)
    if (settings !== props.settings || (download && !props.exportEnabled) || props.settings?.structureCorrect === false) return
    if (download) downloadFile(file, name)
    else emit('generated', { file, name })
  } catch (error) { ElMessage.error(error.message) } finally { busy.value = false }
}
/** 用户主动开启后才允许下载损坏结构的复现样本。 */
const downloadBroken = async () => {
  if (busy.value || !props.exportEnabled || !errorEnabled.value || (props.settings && (!props.settings.structureBroken || !props.settings.exportFile))) return
  const settings = props.settings
  busy.value = true
  try { const file = await createStructureExample('broken'); await showResult(file); if (settings === props.settings && props.exportEnabled && props.settings?.structureBroken !== false && props.settings?.exportFile !== false) downloadFile(file, '历史错误结构_仅供复现.docx') } catch (error) { ElMessage.error(error.message) } finally { busy.value = false }
}
/** 检查用户选择的文件，不对原文件做任何修改。 */
const inspectFile = async (event) => {
  if (props.settings && !props.settings.structureInspect) return
  const file = event.target.files[0]
  event.target.value = ''
  if (!file) return
  try { await showResult(file) } catch (error) { ElMessage.error(error.message) }
}
</script>
<style scoped>
.structure-code { overflow: auto; padding: 16px; background: #f3f5f9; border-radius: 6px; font-size: 12px; line-height: 1.8; }
.error-toggle { display: flex; align-items: center; justify-content: space-between; max-width: 280px; margin: 14px 0; font-size: 13px; }
</style>
