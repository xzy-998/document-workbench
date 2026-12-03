<template>
  <section class="section-card">
    <!-- 原表格数据编辑和排序控制区。 -->
    <div class="section-title"><div><h3>原表格数据</h3><p>两种导出方式使用同一份数据，数字 0 和文本 ID 会正确保留</p></div></div>
    <div class="section-content"><div class="switch-grid"><label><span>编辑示例数据</span><el-switch v-model="editing" :disabled="Boolean(settings)" aria-label="编辑示例数据" /></label><label><span>数值列排序</span><el-switch v-model="sorting" :disabled="Boolean(settings)" aria-label="数值列排序" /></label></div>
      <div class="table-scroll"><table class="data-table"><thead><tr><th v-for="column in columns" :key="column.key">{{ column.label }}<el-button v-if="sorting && column.numeric" text size="small" @click="sortRows(column.key)">{{ sortedColumn === column.key && descending ? '降序' : '升序' }}</el-button></th><th v-if="editing">操作</th></tr></thead><tbody><tr v-for="(row, index) in rows" :key="index"><td v-for="column in columns" :key="column.key"><template v-if="editing"><el-input-number v-if="column.numeric" :model-value="row[column.key]" :aria-label="`第 ${index + 1} 行 ${column.label}`" :controls="false" @change="updateCell(index, column.key, $event)" /><el-input v-else :model-value="row[column.key]" :aria-label="`第 ${index + 1} 行 ${column.label}`" @update:model-value="updateCell(index, column.key, $event)" /></template><span v-else>{{ row[column.key] }}</span></td><td v-if="editing"><el-button v-if="!settings || settings.tableDataRemove" text @click="removeRow(index)">删除</el-button></td></tr></tbody></table></div>
      <el-button v-if="editing && (!settings || settings.tableDataAdd)" style="margin-top: 12px" @click="addRow">新增示例数据行</el-button>
    </div>
  </section>
</template>
<script setup>
import { computed, ref } from 'vue'
const props = defineProps({ settings: { type: Object, default: null }, rows: { type: Array, required: true } })
const emit = defineEmits(['update:rows'])
const localEditing = ref(true), localSorting = ref(true), sortedColumn = ref(''), descending = ref(false)
/** 数据编辑能力由面板控制，单独使用时沿用原开关。 */
const editing = computed({ get: () => props.settings ? props.settings.tableDataEdit !== false : localEditing.value, set: value => { localEditing.value = value } })
/** 排序能力独立于编辑开关，关闭后不改变原数据顺序。 */
const sorting = computed({ get: () => props.settings ? props.settings.tableDataSort !== false : localSorting.value, set: value => { localSorting.value = value } })
// 数据列映射：id/name 是文本，amount1/amount2/amount3 是数值，不通过内容猜测类型。
const columns = [{ key: 'id', label: 'ID', numeric: false }, { key: 'name', label: '姓名', numeric: false }, { key: 'amount1', label: '数值 1', numeric: true }, { key: 'amount2', label: '数值 2', numeric: true }, { key: 'amount3', label: '数值 3', numeric: true }]
/** 更新明确字段，发布新数组而不直接修改父级数据。 */
const updateCell = (index, key, value) => { if (editing.value) emit('update:rows', props.rows.map((row, rowIndex) => rowIndex === index ? { ...row, [key]: value } : row)) }
/** 增加可填写的空数据行，数值字段以空值表示尚未填写。 */
const addRow = () => { if (editing.value && (!props.settings || props.settings.tableDataAdd)) emit('update:rows', [...props.rows, { id: '', name: '', amount1: null, amount2: null, amount3: null }]) }
/** 删除指定数据行，不操作工作台中已生成的工作簿。 */
const removeRow = (index) => { if (editing.value && (!props.settings || props.settings.tableDataRemove)) emit('update:rows', props.rows.filter((_row, rowIndex) => rowIndex !== index)) }
/** 对指定数值列切换升降序，排序在副本上执行。 */
const sortRows = (key) => {
  if (!sorting.value) return
  descending.value = sortedColumn.value === key ? !descending.value : false
  sortedColumn.value = key
  emit('update:rows', [...props.rows].sort((left, right) => (descending.value ? -1 : 1) * (left[key] - right[key])))
}
</script>
<style scoped>
.table-scroll { overflow: auto; }
.data-table { width: 100%; min-width: 820px; border-collapse: collapse; }
.data-table th, .data-table td { padding: 8px; border: 1px solid var(--border-color); font-size: 13px; }
.data-table th { background: #f3f5f9; }
.data-table .el-input-number { width: 120px; }
.data-table td:nth-child(1), .data-table td:nth-child(2) { min-width: 130px; }
</style>
