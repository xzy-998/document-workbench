<template>
  <!-- 用法示例：一个组件完成 DOCX 生成、标记、填写与导出；开关由外部传入。 -->
  <docxWorkbench :settings="settings" />
</template>
<script setup>
import { defineAsyncComponent } from 'vue'
const docxWorkbench = defineAsyncComponent(() => import('../../components/docx/docxWorkbench.vue'))
defineProps({ settings: Object })
</script>
