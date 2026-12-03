<template>
  <section class="section-card">
    <div class="section-title">
      <div>
        <h3>{{ editing ? 'PDF 正文与表单填写' : 'PDF 文件预览' }}</h3>
        <p>第 {{ page + 1 }} 页 · 原有文字保持只读</p>
      </div>
    </div>
    <!-- 单页渲染、真实表单填写与权限覆盖层区。 -->
    <div v-if="errorMessage" class="error-message" role="alert">{{ errorMessage }}</div>
    <div class="pdf-viewport" v-loading="busy">
      <div class="pdf-stage" :style="{ width: `${displayWidth + 40}px`, height: `${displayHeight + 40}px` }">
        <div ref="hostRef" class="pdf-render-host">
          <vueOfficePdf
            :key="`${page}-${scale}`"
            :src="source"
            :options="{ width: displayWidth }"
            @rendered="rendered"
            @error="renderError"
          />
        </div>
        <div
          v-if="!busy && !errorMessage"
          class="pdf-overlays"
          :style="{ width: `${displayWidth}px`, height: `${displayHeight}px` }"
        >
          <pdfFormEditor
            :fields="fields"
            :values="values"
            :regions="regions"
            :disabled="!editing"
            @update:values="emit('update:values', $event)"
          /><pdfRegionLayer
            v-if="marking"
            :regions="regions"
            :page="page"
            :drawing="drawing"
            @add="emit('add-region', $event)"
          />
        </div>
      </div>
    </div>
  </section>
</template>
<script setup>
import { computed, defineAsyncComponent, ref, watch } from 'vue'
const vueOfficePdf = defineAsyncComponent(() => import('@vue-office/pdf'))
const pdfFormEditor = defineAsyncComponent(() => import('../formEditor/pdfFormEditor.vue'))
const pdfRegionLayer = defineAsyncComponent(() => import('../regionLayer/pdfRegionLayer.vue'))
const props = defineProps({
  source: Blob,
  page: Number,
  dimensions: Object,
  scale: Number,
  fields: Array,
  values: Object,
  regions: Array,
  editing: Boolean,
  marking: Boolean,
  drawing: Boolean,
})
const emit = defineEmits(['update:values', 'add-region', 'thumbnail'])
const hostRef = ref(),
  busy = ref(true),
  errorMessage = ref('')
/** 根据当前页旋转方向计算视觉宽度。 */
const displayWidth = computed(
  () => (props.dimensions.rotation % 180 ? props.dimensions.height : props.dimensions.width) * props.scale
)
/** 根据当前页旋转方向计算视觉高度。 */
const displayHeight = computed(
  () => (props.dimensions.rotation % 180 ? props.dimensions.width : props.dimensions.height) * props.scale
)
/** 页面完成渲染后保存真实 canvas 缩略图。 */
const rendered = () => {
  busy.value = false
  const canvas = hostRef.value?.querySelector('canvas')
  if (canvas) emit('thumbnail', { page: props.page, image: canvas.toDataURL('image/png') })
}
/** 显示第三方 PDF 渲染器返回的错误并结束加载。 */
const renderError = (error) => {
  busy.value = false
  errorMessage.value = `PDF 预览失败：${error.message || String(error)}`
}
/** 文件、页面或缩放变化时重新进入渲染状态。 */
watch(
  () => [props.source, props.page, props.scale],
  () => {
    busy.value = true
    errorMessage.value = ''
  }
)
</script>
<style scoped>
.pdf-viewport {
  height: 660px;
  overflow: auto;
  padding: 20px;
  background: #e9edf3;
}
.pdf-stage {
  position: relative;
  margin: 0 auto;
  min-width: 0;
}
.pdf-render-host {
  position: absolute;
  inset: 0;
}
.pdf-overlays {
  position: absolute;
  left: 20px;
  top: 20px;
}
:deep(.vue-office-pdf) {
  height: 100%;
  overflow: hidden !important;
}
:deep(.vue-office-pdf-wrapper) {
  padding: 20px 0 !important;
  background: transparent !important;
}
@media (max-width: 800px) {
  .pdf-viewport {
    height: 500px;
  }
}
</style>
