<template>
  <!-- 用法示例：PDF 表单、权限和预览通过同一组件组合，对外只需要功能配置。 -->
  <pdfWorkbench :settings="settings" />
</template>
<script setup>
import { defineAsyncComponent } from 'vue'
const pdfWorkbench = defineAsyncComponent(() => import('../../components/pdf/pdfWorkbench.vue'))
defineProps({ settings: Object })
</script>
