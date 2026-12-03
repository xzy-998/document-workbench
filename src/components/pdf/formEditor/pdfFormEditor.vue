<template>
  <!-- 真实 AcroForm 字段在 PDF 页面上的填写区，原始版式不参与编辑。 -->
  <div class="pdf-form-layer">
    <div
      v-for="field in fields"
      :key="`${field.key}-${field.widgetIndex}`"
      class="pdf-field"
      :style="getStyle(field)"
      :class="{ locked: isLocked(field) }"
    >
      <textarea v-if="field.type === 'text' && field.multiline" :value="getValue(field)" :aria-label="field.key" :disabled="isLocked(field)" @input="updateValue(field, $event.target.value)" />
      <input
        v-else-if="field.type === 'text'"
        :value="getValue(field)"
        :aria-label="field.key"
        :disabled="isLocked(field)"
        :placeholder="field.key"
        @input="updateValue(field, $event.target.value)"
      /><input
        v-else-if="field.type === 'checkbox'"
        type="checkbox"
        :checked="getValue(field)"
        :aria-label="field.key"
        :disabled="isLocked(field)"
        @change="updateValue(field, $event.target.checked)"
      /><select
        v-else-if="field.type === 'dropdown'"
        :value="getValue(field)"
        :aria-label="field.key"
        :disabled="isLocked(field)"
        @change="updateValue(field, $event.target.value)"
      >
        <option value=""></option>
        <option v-for="option in field.options" :key="option" :value="option">{{ option }}</option>
      </select>
    </div>
  </div>
</template>
<script setup>
import { isPointInRegion } from '../../../shared/regions.js'
const props = defineProps({ fields: Array, values: Object, regions: Array, disabled: Boolean })
const emit = defineEmits(['update:values'])
/** 按真实 PDF 字段的页面比例定位填写控件。 */
const getStyle = (field) => ({
  left: `${field.x * 100}%`,
  top: `${field.y * 100}%`,
  width: `${field.width * 100}%`,
  height: `${field.height * 100}%`,
})
/** 优先展示用户本次填写值，未修改字段展示 PDF 中的原值。 */
const getValue = (field) => (Object.hasOwn(props.values, field.key) ? props.values[field.key] : field.value)
/** 同页禁用范围覆盖字段中心时停止该字段编辑。 */
const isLocked = (field) =>
  props.disabled || field.readOnly ||
  props.regions.some(
    (region) =>
      region.page === field.page &&
      isPointInRegion(region, field.x + field.width / 2, field.y + field.height / 2)
  )
/** 将明确的字段值交给 PDF 工作区保存，禁用时拒绝回写。 */
const updateValue = (field, value) => {
  if (!isLocked(field)) emit('update:values', { ...props.values, [field.key]: value })
}
</script>
<style scoped>
.pdf-form-layer {
  position: absolute;
  inset: 0;
  pointer-events: none;
  z-index: 2;
}
.pdf-field {
  position: absolute;
  pointer-events: auto;
}
.pdf-field textarea,
.pdf-field input:not([type='checkbox']),
.pdf-field select {
  width: 100%;
  height: 100%;
  padding: 2px 6px;
  border: 1px solid #6b9de4;
  background: #eff6fff2;
  color: #25364b;
  font-size: 13px;
  border-radius: 2px;
}
.pdf-field input[type='checkbox'] {
  width: 100%;
  height: 100%;
  margin: 0;
  accent-color: #2563eb;
}
.pdf-field.locked input,
.pdf-field.locked select {
  border-color: #dd8288;
  background: #fff0f1;
}
</style>
