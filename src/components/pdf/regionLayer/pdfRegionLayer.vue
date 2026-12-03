<template>
  <!-- PDF 页面中的归一化权限覆盖层。 -->
  <div
    class="pdf-region-layer"
    :class="{ drawing }"
    @pointerdown="startDrawing"
    @pointermove="moveDrawing"
    @pointerup="finishDrawing"
    @pointercancel="cancelDrawing"
  >
    <div v-for="region in visibleRegions" :key="region.id" class="pdf-region" :style="getStyle(region)">
      <span>{{ region.name }} · 禁用</span>
    </div>
    <div v-if="draftRegion" class="pdf-region draft" :style="getStyle(draftRegion)"></div>
  </div>
</template>
<script setup>
import { computed, ref } from 'vue'
import { createRegion, normalizeRegion } from '../../../shared/regions.js'
const props = defineProps({ regions: Array, page: Number, drawing: Boolean })
const emit = defineEmits(['add'])
const draftRegion = ref(null)
let pointerStart = null
/** 仅展示当前 PDF 页面的禁用范围。 */
const visibleRegions = computed(() => props.regions.filter((region) => region.page === props.page))
/** 将归一化区域坐标转换为百分比覆盖样式。 */
const getStyle = (region) => ({
  left: `${region.x * 100}%`,
  top: `${region.y * 100}%`,
  width: `${region.width * 100}%`,
  height: `${region.height * 100}%`,
})
/** 在框选模式中记录起点并捕获指针。 */
const startDrawing = (event) => {
  if (!props.drawing || event.button !== 0) return
  const rect = event.currentTarget.getBoundingClientRect()
  pointerStart = { x: (event.clientX - rect.left) / rect.width, y: (event.clientY - rect.top) / rect.height }
  event.currentTarget.setPointerCapture(event.pointerId)
  event.preventDefault()
}
/** 更新当前 PDF 页内的拖框尺寸。 */
const moveDrawing = (event) => {
  if (!pointerStart) return
  const rect = event.currentTarget.getBoundingClientRect(),
    x = Math.max(0, Math.min(1, (event.clientX - rect.left) / rect.width)),
    y = Math.max(0, Math.min(1, (event.clientY - rect.top) / rect.height))
  draftRegion.value = normalizeRegion({
    page: props.page,
    x: Math.min(x, pointerStart.x),
    y: Math.min(y, pointerStart.y),
    width: Math.abs(x - pointerStart.x),
    height: Math.abs(y - pointerStart.y),
  })
}
/** 保存具有可见面积的 PDF 禁用范围。 */
const finishDrawing = () => {
  if (draftRegion.value?.width > 0.005 && draftRegion.value?.height > 0.005)
    emit('add', createRegion({ ...draftRegion.value, id: crypto.randomUUID() }, props.regions.length))
  cancelDrawing()
}
/** 清理结束或被系统取消的框选状态。 */
const cancelDrawing = () => {
  pointerStart = null
  draftRegion.value = null
}
</script>
<style scoped>
.pdf-region-layer {
  position: absolute;
  inset: 0;
  pointer-events: none;
  z-index: 3;
}
.pdf-region-layer.drawing {
  pointer-events: auto;
  cursor: crosshair;
  touch-action: none;
}
.pdf-region {
  position: absolute;
  border: 1.5px solid #d85057;
  background: #d8505715;
}
.pdf-region span {
  position: absolute;
  left: 0;
  top: -20px;
  font-size: 10px;
  line-height: 18px;
  color: #fff;
  background: #d85057;
  white-space: nowrap;
  padding: 0 4px;
}
</style>
