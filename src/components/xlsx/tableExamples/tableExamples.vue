<template>
  <div>
    <!-- 原数据与两种独立导出组件的使用组合区。 -->
    <tableData :settings="settings" v-show="settings.tableData" v-model:rows="rows" />
    <htmlTableExport :settings="settings" v-show="settings.htmlExport" :rows="rows" :export-enabled="settings.exportFile" @generated="emit('generated', $event)" />
    <styledTableExport :settings="settings" v-show="settings.styledExport" :rows="rows" :export-enabled="settings.exportFile" @generated="emit('generated', $event)" />
  </div>
</template>
<script setup>
import { defineAsyncComponent, ref } from 'vue'
import { createOriginalRows } from '../tableData/tableRows.js'
const tableData = defineAsyncComponent(() => import('../tableData/tableData.vue'))
const htmlTableExport = defineAsyncComponent(() => import('../htmlTableExport/htmlTableExport.vue'))
const styledTableExport = defineAsyncComponent(() => import('../styledTableExport/styledTableExport.vue'))
defineProps({ settings: { type: Object, required: true } })
const emit = defineEmits(['generated'])
const rows = ref(createOriginalRows())
</script>
