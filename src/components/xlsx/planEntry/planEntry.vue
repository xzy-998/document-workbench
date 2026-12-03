<template>
  <section class="section-card">
    <!-- 采招计划录入容器：持有计划记录状态，组合导入、模板下载与审批导出三个独立功能组件。 -->
    <div class="section-title">
      <div>
        <h3>采招计划录入</h3>
        <p>移植自采招平台：模板下载、明细导入与审批导出，附件以 OLE 内嵌对象随文件往返</p>
      </div>
      <el-tag effect="plain">共 {{ records.length }} 条计划</el-tag>
    </div>
    <div class="section-content">
      <div class="action-bar">
        <planImportCard :settings="controlledSettings" :record-count="records.length" @imported="receiveImport" />
        <planTemplateCard :settings="controlledSettings" />
        <planExportCard :settings="controlledSettings" :records="records" @exported="emit('exported', $event)" />
        <el-button v-if="sampleEnabled" @click="loadSampleRows">填入示例数据</el-button>
        <el-button v-if="records.length" @click="clearRecords">清空明细</el-button>
        <el-input v-if="filterEnabled && records.length" v-model="filterText" clearable style="width: 180px" aria-label="搜索计划明细" placeholder="搜索名称、部门或备注" />
        <span class="inline-status">{{ filterText && filterEnabled ? `匹配 ${filteredRecords.length}/${records.length} 条` : lastSource }}</span>
      </div>
      <div v-if="issues.length" class="plan-issues" role="alert">
        <strong>导入提示（{{ issues.length }} 处）</strong>
        <p v-for="(issue, index) in issues.slice(0, 12)" :key="index">
          {{ issue.row ? `第${issue.row}行 ` : '' }}{{ issue.header }}{{ issue.value ? `「${issue.value}」` : '' }}{{ issue.message }}
        </p>
        <p v-if="issues.length > 12">…… 其余 {{ issues.length - 12 }} 处问题未逐条展示</p>
      </div>
      <div v-if="records.length" class="table-scroll">
        <table class="data-table plan-table">
          <thead>
            <tr>
              <th>序号</th><th>计划名称</th><th>经办部门</th><th>计划类型</th><th>采购方式</th><th>业务类型</th><th>业务大类</th><th>估算含税金额</th><th>条线部门</th><th>附件</th><th>操作</th>
            </tr>
          </thead>
          <tbody>
            <tr v-for="row in filteredRecords" :key="row.__index">
              <td>{{ row.__index + 1 }}</td>
              <td class="plan-name">
                <el-input v-if="editEnabled" :model-value="row.基本信息_计划名称" size="small" aria-label="计划名称" placeholder="计划名称" @update:model-value="updateRecordField(row.__index, '基本信息_计划名称', $event)" />
                <template v-else>{{ row.基本信息_计划名称 || '（待补填）' }}</template>
              </td>
              <td>{{ departmentText(row.基本信息_经办部门) }}</td>
              <td>
                <el-select v-if="editEnabled" :model-value="row.基本信息_计划类型" size="small" aria-label="计划类型" style="width: 120px" @change="updateRecordField(row.__index, '基本信息_计划类型', $event)">
                  <el-option v-for="option in planListOptions.planTypes" :key="option.value" :label="option.label" :value="option.value" />
                </el-select>
                <template v-else>{{ row.基本信息_计划类型 }}</template>
              </td>
              <td>
                <el-select v-if="editEnabled" :model-value="row.基本信息_采购方式" size="small" aria-label="采购方式" style="width: 110px" @change="updateRecordField(row.__index, '基本信息_采购方式', $event)">
                  <el-option v-for="option in planListOptions.transactionMethods" :key="option.value" :label="option.label" :value="option.value" />
                </el-select>
                <template v-else>{{ row.基本信息_采购方式 }}</template>
              </td>
              <td>{{ businessTypeLabel(row.基本信息_业务类型) }}</td>
              <td>{{ categoryText(row.基本信息_业务大类Code) }}</td>
              <td class="plan-amount">
                <el-input-number v-if="editEnabled" :model-value="Number(row.基本信息_估算含税金额) || undefined" :min="0" :controls="false" size="small" aria-label="估算含税金额" style="width: 120px" @change="updateRecordField(row.__index, '基本信息_估算含税金额', $event ?? 0)" />
                <template v-else>{{ formatAmount(row.基本信息_估算含税金额) }}</template>
              </td>
              <td>{{ lineDepartmentText(row.采购属性信息_对口集团条线部门) }}</td>
              <td class="plan-attachments">
                <template v-if="attachmentEditable">
                  <span v-for="(file, fileIndex) in row.其他信息_附件" :key="fileIndex" class="plan-file-item">
                    <button class="plan-file-link" type="button" @click="downloadAttachment(file)">{{ file.name }}</button>
                    <button class="plan-file-remove" type="button" aria-label="移除附件" @click="removeAttachment(row.__index, fileIndex)">×</button>
                  </span>
                  <label class="plan-file-add">添加<input type="file" aria-label="添加附件" @change="addAttachment(row.__index, $event)" /></label>
                </template>
                <template v-else>
                  <span v-for="(file, fileIndex) in row.其他信息_附件" :key="fileIndex">{{ file.name }}{{ fileIndex < row.其他信息_附件.length - 1 ? '、' : '' }}</span>
                  <span v-if="!row.其他信息_附件?.length">-</span>
                </template>
              </td>
              <td><el-button text type="danger" size="small" @click="removeRecord(row.__index)">删除</el-button></td>
            </tr>
          </tbody>
        </table>
      </div>
      <el-empty v-else description="导入文件或填入示例数据开始使用" :image-size="60" />
    </div>
  </section>
</template>
<script setup>
import { computed, defineAsyncComponent, ref } from 'vue'
import { ElMessage } from 'element-plus'
import { downloadFile } from '../../../shared/downloadFile.js'
import { isFeatureEnabled } from '../../controlPanel/featureSettings.js'
import { createXlsxOptions } from '../workbenchOptions.js'
import { createSamplePlanRows, getPlanCategoryText, getPlanDepartmentText, getPlanLineDepartmentText, getPlanBusinessTypeLabel, planListOptions } from './planModel.js'
const planImportCard = defineAsyncComponent(() => import('./planImportCard.vue'))
const planTemplateCard = defineAsyncComponent(() => import('./planTemplateCard.vue'))
const planExportCard = defineAsyncComponent(() => import('./planExportCard.vue'))
const props = defineProps({ settings: { type: Object, default: null } })
const emit = defineEmits(['exported'])
/** 合并调用方部分配置并计算有效开关，未传 settings 时三个功能组件按独立模式运行。 */
const controlledSettings = computed(() => {
  if (!props.settings) return null
  const options = { ...createXlsxOptions(), ...props.settings }
  return Object.fromEntries(Object.keys(options).map(key => [key, isFeatureEnabled('xlsx', options, key)]))
})
const sampleEnabled = computed(() => !controlledSettings.value || controlledSettings.value.planSampleRows !== false)
const attachmentEditable = computed(() => !controlledSettings.value || controlledSettings.value.planExport !== false)
const editEnabled = computed(() => !controlledSettings.value || controlledSettings.value.planEdit !== false)
const filterEnabled = computed(() => !controlledSettings.value || controlledSettings.value.planFilter !== false)
const records = ref([])
const issues = ref([])
const lastSource = ref('尚未导入')
const filterText = ref('')
/** 按关键词过滤计划名称、部门、备注与计划类型，保留原始序号列。 */
const filteredRecords = computed(() => {
  const keyword = filterText.value.trim().toLowerCase()
  const marked = records.value.map((row, index) => ({ ...row, __index: index }))
  if (!keyword) return marked
  return marked.filter(row => [row.基本信息_计划名称, row.基本信息_计划类型, row.基本信息_采购方式, row.其他信息_备注, getPlanDepartmentText(row.基本信息_经办部门)]
    .some(value => String(value || '').toLowerCase().includes(keyword)))
})
/** 更新指定计划行的明确字段，发布新数组不修改原行。 */
const updateRecordField = (index, field, value) => {
  if (!editEnabled.value) return
  records.value = records.value.map((row, rowIndex) => (rowIndex === index ? { ...row, [field]: value } : row))
}
/** 接收导入解析结果，记录字段与附件合并为表单存储格式。 */
const receiveImport = ({ rows, issues: importIssues }) => {
  records.value = rows.map(record => ({ ...record.data, 其他信息_附件: record.attachmentFiles.map(file => ({ name: file.name, bytes: file.bytes })) }))
  issues.value = importIssues
  lastSource.value = `已导入 ${rows.length} 条`
  if (importIssues.length) ElMessage.warning(`计划明细已导入，${importIssues.length} 处内容未匹配，请检查`)
  else ElMessage.success('计划明细导入成功')
}
/** 载入示例计划行，便于不导入文件也能体验审批导出。 */
const loadSampleRows = () => {
  records.value = createSamplePlanRows()
  issues.value = []
  lastSource.value = '示例数据'
  ElMessage.success('已填入示例计划数据')
}
const clearRecords = () => {
  records.value = []
  issues.value = []
  lastSource.value = '尚未导入'
}
const removeRecord = (index) => { records.value = records.value.filter((_row, rowIndex) => rowIndex !== index) }
/** 为指定计划行挂接本地附件文件，导出时以内嵌对象写入。 */
const addAttachment = (index, event) => {
  const file = event.target.files[0]
  event.target.value = ''
  if (!file || !attachmentEditable.value) return
  file.arrayBuffer().then(buffer => {
    records.value = records.value.map((row, rowIndex) => rowIndex === index
      ? { ...row, 其他信息_附件: [...(row.其他信息_附件 || []), { name: file.name, bytes: new Uint8Array(buffer) }] }
      : row)
    ElMessage.success(`附件「${file.name}」已挂接`)
  }).catch(() => ElMessage.error('附件读取失败'))
}
const removeAttachment = (index, fileIndex) => {
  if (!attachmentEditable.value) return
  records.value = records.value.map((row, rowIndex) => rowIndex === index
    ? { ...row, 其他信息_附件: row.其他信息_附件.filter((_file, currentIndex) => currentIndex !== fileIndex) }
    : row)
}
/** 下载挂接的附件原始字节。 */
const downloadAttachment = (file) => {
  if (!file.bytes?.length) { ElMessage.warning('该附件没有文件内容'); return }
  downloadFile(new Blob([file.bytes]), file.name)
}
const departmentText = (code) => getPlanDepartmentText(code) || '-'
const businessTypeLabel = (code) => getPlanBusinessTypeLabel(code) || '-'
const categoryText = (paths) => getPlanCategoryText(paths) || '-'
const lineDepartmentText = (codes) => getPlanLineDepartmentText(codes) || '-'
/** 金额按千分位展示，空值显示占位符。 */
const formatAmount = (value) => value === '' || value === undefined || value === null ? '-' : Number(value).toLocaleString('zh-CN', { minimumFractionDigits: 0, maximumFractionDigits: 2 })
</script>
<style scoped>
.plan-issues { border: 1px solid #f3d19e; background: #fdf6ec; color: #8492a6; border-radius: 6px; padding: 10px 14px; margin-bottom: 14px; font-size: 12px; }
.plan-issues strong { color: #b88230; }
.plan-issues p { margin: 4px 0; }
.table-scroll { overflow: auto; }
.plan-table { width: 100%; min-width: 1080px; border-collapse: collapse; }
.plan-table th, .plan-table td { padding: 8px; border: 1px solid var(--border-color); font-size: 13px; vertical-align: top; }
.plan-table th { background: #f3f5f9; white-space: nowrap; }
.plan-name { min-width: 180px; max-width: 260px; }
.plan-amount { text-align: right; white-space: nowrap; }
.plan-attachments { min-width: 140px; max-width: 220px; }
.plan-file-item { display: inline-flex; align-items: center; margin-right: 6px; }
.plan-file-link { border: 0; background: none; color: #2563eb; cursor: pointer; padding: 0; font-size: 12px; }
.plan-file-remove { border: 0; background: none; color: #db5458; cursor: pointer; padding: 0 2px; font-size: 13px; line-height: 1; }
.plan-file-add { color: #2563eb; cursor: pointer; font-size: 12px; }
.plan-file-add input { display: none; }
</style>
