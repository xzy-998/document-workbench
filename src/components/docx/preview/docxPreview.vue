<template>
  <section class="section-card">
    <!-- 独立只读预览区，与正文编辑区共享已渲染版式。 -->
    <div class="section-title">
      <div>
        <h3>文档实时预览</h3>
        <p>展示当前填写结果，不附带编辑框与权限标记</p>
      </div>
    </div>
    <div ref="viewportRef" class="document-viewport">
      <div ref="hostRef" class="preview-host" v-html="html"></div>
      <el-empty v-if="!html" description="等待文档渲染" />
    </div>
  </section>
</template>
<script setup>
import { ref, watch } from 'vue'
const props = defineProps({ html: String, scrollPosition: Number, scrollSync: Boolean })
const viewportRef = ref(),
  hostRef = ref()
/** 按编辑区的滚动比例同步预览位置。 */
watch(
  () => props.scrollPosition,
  (position) => {
    if (props.scrollSync && viewportRef.value)
      viewportRef.value.scrollTop =
        position * Math.max(0, viewportRef.value.scrollHeight - viewportRef.value.clientHeight)
  }
)
</script>
<style scoped>
.preview-host {
  width: max-content;
  min-width: 100%;
}
:deep(.editor-docx-wrapper) {
  background: transparent;
  padding: 0;
}
:deep(.editor-docx-wrapper > section) {
  margin-bottom: 20px;
}
:deep(.docx-fill-field) {
  display: inline-block;
  min-width: 90px;
  min-height: 1.5em;
  padding: 0 3px;
  border-bottom: 1px solid currentColor;
  vertical-align: baseline;
}
</style>
