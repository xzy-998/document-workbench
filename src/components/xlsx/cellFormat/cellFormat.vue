<template>
  <!-- 当前单元格格式设置区。 -->
  <div class="action-bar">
    <span class="inline-status">选中：{{ address || '无' }}</span
    ><el-button :disabled="disabled" @click="emit('format', { bold: !style.font?.bold })">加粗</el-button
    ><el-select
      :model-value="style.alignment?.horizontal || 'left'"
      :disabled="disabled"
      aria-label="单元格对齐"
      style="width: 110px"
      @change="emit('format', { horizontal: $event })"
      ><el-option label="左对齐" value="left" /><el-option label="居中" value="center" /><el-option
        label="右对齐"
        value="right" /></el-select
    ><label
      >背景色
      <input
        type="color"
        :disabled="disabled"
        :value="`#${style.fill?.fgColor?.rgb || 'FFFFFF'}`"
        aria-label="单元格背景色"
        @input="emit('format', { fill: $event.target.value })"
    /></label>
  </div>
</template>
<script setup>
defineProps({ address: String, disabled: Boolean, style: { type: Object, default: () => ({}) } })
const emit = defineEmits(['format'])
</script>
<style scoped>
label {
  font-size: 12px;
  display: flex;
  align-items: center;
}
input {
  width: 30px;
  height: 26px;
  margin-left: 8px;
  padding: 0;
  border: 0;
}
</style>
