<template>
  <section class="section-card">
    <!-- 合同模板库：模板导入、字段解析、版本管理与合同生成，移植自合同管理平台。 -->
    <div class="section-title">
      <div>
        <h3>合同模板库</h3>
        <p>读取模板内“字段、默认值、区域类型”表格与签署区域配置，填写变量后生成合同</p>
      </div>
      <el-tag v-if="currentTemplate" type="success" effect="plain">已选 {{ currentTemplate.name }}</el-tag>
    </div>
    <div class="section-content">
      <p class="feature-note">
        模板内须包含首行为“字段、默认值、区域类型”的表格；区域类型为“核心条款”的字段生成时只读。
        没有模板时可先生成示例模板；由签署区域标记组件保存的区域会自动带入对应字段。
      </p>
      <input ref="inputRef" type="file" class="file-input" accept=".docx" aria-label="选择合同模板" @change="readTemplate" />
      <div class="action-bar">
        <el-button @click="inputRef.click()">导入合同模板</el-button>
        <el-button v-if="exampleEnabled" :loading="busy" @click="createExampleTemplate">生成示例模板</el-button>
        <el-select v-if="templates.length > 1" :model-value="activeId" aria-label="切换合同模板" style="width: 200px" @change="switchTemplate">
          <el-option v-for="template in templates" :key="template.id" :value="template.id" :label="`${template.name}（v${template.versions.length}）`" />
        </el-select>
        <el-button v-if="currentTemplate && downloadEnabled" @click="downloadTemplateFile">下载模板原件</el-button>
        <el-button v-if="currentTemplate && deriveEnabled" @click="deriveTemplate">派生新模板</el-button>
        <span class="inline-status">{{ statusText }}</span>
      </div>
      <div v-if="errorMessage" class="error-message" role="alert">{{ errorMessage }}</div>
      <template v-if="currentTemplate">
        <!-- 模板表格字段：核心条款只读，其余填写后随区域配置一并保留。 -->
        <div v-if="currentTemplate.fields.length" class="field-group">
          <h4>模板字段（{{ currentTemplate.fields.length }}）</h4>
          <div v-for="field in currentTemplate.fields" :key="field.prop" class="field-row">
            <label :class="{ locked: field.locked }">
              <span>{{ field.prop }}{{ field.locked ? ' · 核心条款' : '' }}</span>
              <el-input v-model="values[field.prop]" :disabled="field.locked || busy" :aria-label="`字段 ${field.prop}`" placeholder="填写变量值" />
            </label>
          </div>
        </div>
        <el-empty v-else description="模板中没有字段表格，仅保留区域配置" :image-size="48" />
        <!-- 区域字段：由模板内嵌区域配置派生，值写入区域元数据。 -->
        <div v-if="currentTemplate.regions.length" class="field-group">
          <h4>区域字段（{{ currentTemplate.regions.length }}）</h4>
          <div v-for="region in currentTemplate.regions" :key="region.id" class="field-row">
            <label>
              <span>{{ region.prop || region.name }} · 第 {{ region.page + 1 }} 页</span>
              <el-input v-model="region.value" :aria-label="`区域 ${region.prop || region.name}`" placeholder="填写区域值" :disabled="busy" />
            </label>
          </div>
        </div>
        <!-- 版本历史：同名模板导入即形成新版本，可随时恢复。 -->
        <div v-if="versionEnabled && currentTemplate.versions.length > 1" class="field-group">
          <h4>版本历史（{{ currentTemplate.versions.length }}）</h4>
          <div v-for="(version, index) in currentTemplate.versions" :key="version.importedAt" class="version-row">
            <span>v{{ index + 1 }} · {{ formatTime(version.importedAt) }} · {{ version.fields.length }} 字段 / {{ version.regions.length }} 区域</span>
            <el-button size="small" :disabled="isVersionActive(index) || busy" @click="restoreVersion(index)">恢复此版本</el-button>
          </div>
        </div>
        <el-button type="primary" class="generate-button" :loading="busy" @click="generateContract">生成合同并载入工作区</el-button>
      </template>
      <el-empty v-else description="导入合同模板开始使用" :image-size="60" />
    </div>
  </section>
</template>
<script setup>
import { computed, ref } from 'vue'
import { ElMessage } from 'element-plus'
import { downloadFile } from '../../../shared/downloadFile.js'
import { readRegionsFromDocx } from '../../../shared/regions.js'
import { embedTemplateRegions, readContractTemplate } from './contractTemplateModel.js'
const props = defineProps({ settings: { type: Object, default: null } })
const emit = defineEmits(['generated'])
const inputRef = ref()
const templates = ref([])
const activeId = ref('')
const values = ref({})
const busy = ref(false)
const errorMessage = ref('')
const statusText = ref('尚未选择模板')
/** 模板库开关与子能力由控制面板控制；独立使用时全部可用。 */
const versionEnabled = computed(() => !props.settings || props.settings.contractVersions !== false)
const deriveEnabled = computed(() => !props.settings || props.settings.contractVersions !== false)
const exampleEnabled = computed(() => !props.settings || props.settings.contractExampleTemplate !== false)
const stripRedText = computed(() => Boolean(props.settings?.contractStripRed))
const downloadEnabled = computed(() => !props.settings || props.settings.exportFile !== false)
const currentTemplate = computed(() => templates.value.find(template => template.id === activeId.value) || null)
const formatTime = (value) => new Date(value).toLocaleString('zh-CN', { hour12: false })
/** 读取用户选取的模板：解析字段表格与内嵌区域，同名模板归入版本历史。 */
const readTemplate = async (event) => {
  const file = event.target.files[0]
  event.target.value = ''
  if (!file || busy.value) return
  await intakeTemplate(file, file.name)
}
/** 解析模板文件并归入库：同名模板追加版本，新名称创建模板记录。 */
const intakeTemplate = async (file, name) => {
  busy.value = true
  errorMessage.value = ''
  try {
    const [fields, regions] = await Promise.all([
      readContractTemplate(file, name),
      readRegionsFromDocx(file),
    ])
    const record = createTemplateRecord(file, name, fields, regions)
    const existing = templates.value.find(item => item.name === record.name)
    if (existing) {
      existing.versions.push({ file, fields, regions, importedAt: Date.now() })
      applyVersion(existing, existing.versions.length - 1)
      statusText.value = `${record.name} 已导入为 v${existing.versions.length}`
      ElMessage.success(`模板已更新到 v${existing.versions.length}`)
    } else {
      templates.value.push(record)
      applyVersion(record, 0)
      statusText.value = `${record.name} 已导入`
      ElMessage.success('合同模板已导入')
    }
  } catch (error) {
    errorMessage.value = `模板导入失败：${error.message}`
    ElMessage.error(errorMessage.value)
  } finally {
    busy.value = false
  }
}
/** 生成含字段表格、红字说明与签署占位的示例模板，下载并直接载入库。 */
const createExampleTemplate = async () => {
  if (busy.value || !exampleEnabled.value) return
  busy.value = true
  errorMessage.value = ''
  try {
    const { Document, Packer, Paragraph, Table, TableRow, TableCell, TextRun, HeadingLevel, WidthType } = await import('docx')
    const cell = (text, options = {}) => new TableCell({ children: [new Paragraph(text)], width: { size: 28, type: WidthType.PERCENTAGE }, ...options })
    const document = new Document({
      sections: [{
        children: [
          new Paragraph({ text: '天然气采购框架合同（示例）', heading: HeadingLevel.HEADING_1 }),
          new Paragraph({ children: [new TextRun({ text: '说明：红字为模板填写指引，生成合同时可选择自动清理。', color: 'FF0000' })] }),
          new Paragraph('甲方（需方）：甲方名称'),
          new Paragraph('乙方（供方）：乙方名称'),
          new Paragraph('一、合同标的'),
          new Paragraph('乙方向甲方供应天然气，估算含税金额为合同金额（元）。'),
          new Paragraph('二、履行期限'),
          new Paragraph('自签署日期起至下一年度同一日期止。'),
          new Paragraph('三、违约责任'),
          new Paragraph('违约责任按国家有关法律法规执行，赔偿对方实际损失。'),
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({ children: [cell('字段'), cell('默认值'), cell('区域类型')] }),
              new TableRow({ children: [cell('合同编号'), cell('HT-2026-001'), cell('普通')] }),
              new TableRow({ children: [cell('甲方名称'), cell('上海燃气有限公司'), cell('普通')] }),
              new TableRow({ children: [cell('乙方名称'), cell('（示例供应商）'), cell('普通')] }),
              new TableRow({ children: [cell('合同金额'), cell('4800000'), cell('普通')] }),
              new TableRow({ children: [cell('签署日期'), cell(''), cell('普通')] }),
              new TableRow({ children: [cell('违约责任'), cell('按国家有关法律法规执行'), cell('核心条款')] }),
            ],
          }),
        ],
      }],
    })
    const file = await Packer.toBlob(document)
    if (!exampleEnabled.value) return
    await intakeTemplate(new File([file], '天然气采购框架合同（示例）.docx', { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }), '天然气采购框架合同（示例）.docx')
    if (downloadEnabled.value) downloadFile(file, '天然气采购框架合同（示例）.docx')
  } catch (error) {
    errorMessage.value = `示例模板生成失败：${error.message}`
  } finally {
    busy.value = false
  }
}
/** 在多个已导入模板之间切换，保留各模板的版本与填写状态。 */
const switchTemplate = (id) => {
  const template = templates.value.find(item => item.id === id)
  if (!template) return
  applyVersion(template, template.activeVersion || 0)
  statusText.value = `已切换到 ${template.name}`
}
/** 创建模板记录，字段默认值进入可编辑状态。 */
const createTemplateRecord = (file, name, fields, regions) => ({
  id: crypto.randomUUID(),
  name: String(name).replace(/\.docx$/i, ''),
  activeVersion: 0,
  versions: [{ file, fields, regions, importedAt: Date.now() }],
})
/** 切换到指定版本并按其字段默认值重建填写状态。 */
const applyVersion = (template, index) => {
  const version = template.versions[index]
  template.file = version.file
  template.fields = version.fields
  template.regions = version.regions
  template.activeVersion = index
  activeId.value = template.id
  values.value = Object.fromEntries(version.fields.map(field => [field.prop, field.value]))
}
const isVersionActive = (index) => currentTemplate.value?.activeVersion === index
const restoreVersion = (index) => {
  const template = currentTemplate.value
  if (!template || !versionEnabled.value || busy.value) return
  applyVersion(template, index)
  statusText.value = `${template.name} 已恢复 v${index + 1}`
  ElMessage.success(`已恢复 v${index + 1}`)
}
/** 派生：以当前版本为底稿创建新模板记录，原模板版本保留。 */
const deriveTemplate = () => {
  const template = currentTemplate.value
  if (!template || !deriveEnabled.value || busy.value) return
  const derived = createTemplateRecord(template.file, `${template.name}（派生）`, template.fields.map(field => ({ ...field })), template.regions.map(region => ({ ...region })))
  templates.value.push(derived)
  applyVersion(derived, 0)
  statusText.value = `${derived.name} 已创建`
  ElMessage.success('派生模板已创建')
}
const downloadTemplateFile = () => {
  const template = currentTemplate.value
  if (!template || !downloadEnabled.value) return
  downloadFile(template.file, `${template.name}.docx`)
}
/** 将区域值与表格字段写入模板元数据生成合同文件，可选清理红字说明。 */
const generateContract = async () => {
  const template = currentTemplate.value
  if (!template || busy.value) return
  busy.value = true
  errorMessage.value = ''
  try {
    const document = await embedTemplateRegions(template.file, template.regions, `${template.name}-合同.docx`, { stripRedText: stripRedText.value })
    emit('generated', { file: document, name: `${template.name}-合同.docx` })
    statusText.value = `已生成 ${template.name}-合同.docx`
    ElMessage.success(stripRedText.value ? '合同已生成（红字说明已清理）' : '合同已生成')
  } catch (error) {
    errorMessage.value = `合同生成失败：${error.message}`
  } finally {
    busy.value = false
  }
}
</script>
<style scoped>
.field-group { margin-top: 16px; }
.field-group h4 { margin: 0 0 8px; font-size: 13px; color: var(--muted-color); }
.field-row label { display: grid; grid-template-columns: 220px 1fr; align-items: center; margin-bottom: 8px; font-size: 13px; }
.field-row label.locked span { color: var(--muted-color); }
.version-row { display: flex; align-items: center; justify-content: space-between; font-size: 12px; color: var(--muted-color); padding: 4px 0; }
.generate-button { margin-top: 16px; }
</style>
