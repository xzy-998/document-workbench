<template>
  <!-- 用法示例：工作簿解析和编辑逻辑封装在组件内，页面只负责提供开关。 -->
  <xlsxWorkbench :settings="settings" />
</template>
<script setup>
import { defineAsyncComponent } from 'vue'
const xlsxWorkbench = defineAsyncComponent(() => import('../../components/xlsx/xlsxWorkbench.vue'))
defineProps({ settings: Object })
</script>
