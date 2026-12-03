<template>
  <!-- 字符与段落工具均作用于当前填写项，父能力关闭时不显示入口。 -->
  <div class="format-toolbar" role="toolbar" aria-label="正文格式工具">
    <div class="action-bar">
      <el-button :disabled="!selectedField" :aria-pressed="Boolean(format.bold)" @click="emit('format', { bold: !format.bold })"><b>加粗</b></el-button>
      <el-button :disabled="!selectedField" @click="emit('format', { italic: !format.italic })"><i>斜体</i></el-button>
      <el-button :disabled="!selectedField" @click="emit('format', { underline: !format.underline })"><u>下划线</u></el-button>
      <el-select :model-value="format.fontSize || 12" :disabled="!selectedField" style="width: 90px" aria-label="填写字号" @change="emit('format', { fontSize: $event })"><el-option v-for="size in [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 36]" :key="size" :label="`${size} pt`" :value="size" /></el-select>
      <label class="color-label">文字颜色<input type="color" :value="format.color ? '#' + format.color.replace('#', '') : '#25364b'" :disabled="!selectedField" aria-label="填写文字颜色" @input="emit('format', { color: $event.target.value })" /></label>
      <template v-if="settings.fontFamily !== false">
        <el-select :model-value="format.fontFamily || ''" :disabled="!selectedField" placeholder="继承原文字体" style="width: 150px" aria-label="填写字体" @change="emit('format', { fontFamily: $event })"><el-option v-for="font in ['宋体', '仿宋', '黑体', '楷体', '微软雅黑', 'Arial', 'Times New Roman']" :key="font" :label="font" :value="font" /></el-select>
        <el-button :disabled="!selectedField" @click="emit('format', { strike: !format.strike })"><s>删除线</s></el-button>
        <el-button :disabled="!selectedField" @click="emit('format', { verticalAlign: format.verticalAlign === 'superscript' ? 'baseline' : 'superscript' })">上标</el-button>
        <el-button :disabled="!selectedField" @click="emit('format', { verticalAlign: format.verticalAlign === 'subscript' ? 'baseline' : 'subscript' })">下标</el-button>
        <label class="color-label">高亮<input type="color" :value="format.highlight ? '#' + format.highlight.replace('#', '') : '#ffff00'" :disabled="!selectedField" aria-label="文字高亮" @input="emit('format', { highlight: $event.target.value })" /></label>
      </template>
      <el-button :disabled="!selectedField" @click="emit('format', { clear: true })">清除填写格式</el-button>
    </div>
    <!-- 段落操作会额外校验整段是否包含受保护的模板原文。 -->
    <div v-if="settings.paragraphFormatting !== false" class="action-bar">
      <el-button v-for="item in alignmentOptions" :key="item.value" :disabled="!selectedField" @click="emit('format', { alignment: item.value })">{{ item.label }}</el-button>
      <el-select :model-value="format.heading || 0" :disabled="!selectedField" style="width: 110px" aria-label="段落样式" @change="emit('format', { heading: $event })"><el-option v-for="level in [0, 1, 2, 3]" :key="level" :label="level ? `标题 ${level}` : '正文'" :value="level" /></el-select>
      <el-select :model-value="format.listStyle || 'none'" :disabled="!selectedField" style="width: 115px" aria-label="段落列表" @change="emit('format', { listStyle: $event })"><el-option label="无列表" value="none" /><el-option label="项目符号" value="disc" /><el-option label="编号列表" value="decimal" /></el-select>
      <el-button :disabled="!selectedField" @click="emit('format', { indent: Math.max(0, (format.indent || 0) - 18) })">减少缩进</el-button>
      <el-button :disabled="!selectedField" @click="emit('format', { indent: (format.indent || 0) + 18 })">增加缩进</el-button>
      <el-button :disabled="!selectedField" @click="emit('format', { firstLine: (format.firstLine || 0) ? 0 : 24 })">首行缩进</el-button>
      <el-select :model-value="format.lineHeight || 1.15" :disabled="!selectedField" style="width: 110px" aria-label="段落行距" @change="emit('format', { lineHeight: $event })"><el-option v-for="value in [1, 1.15, 1.5, 2, 2.5, 3]" :key="value" :label="`${value} 倍行距`" :value="value" /></el-select>
      <el-select :model-value="format.spaceAfter || 0" :disabled="!selectedField" style="width: 115px" aria-label="段后间距" @change="emit('format', { spaceAfter: $event })"><el-option v-for="value in [0, 6, 12, 18, 24]" :key="value" :label="`段后 ${value} pt`" :value="value" /></el-select>
    </div>
    <p class="feature-note">{{ selectedField ? '格式应用于当前填写项；整段保护规则同时生效。' : '先点击文档中的可填写项。' }}</p>
  </div>
</template>
<script setup>
defineProps({ selectedField: String, format: { type: Object, default: () => ({}) }, settings: { type: Object, default: () => ({}) } })
const emit = defineEmits(['format'])
// 对齐枚举：left 左对齐、center 居中、right 右对齐、both 两端对齐。
const alignmentOptions = [{ value: 'left', label: '左对齐' }, { value: 'center', label: '居中' }, { value: 'right', label: '右对齐' }, { value: 'both', label: '两端对齐' }]
</script>
<style scoped>
.format-toolbar { border-bottom: 1px solid var(--border-color); padding-bottom: 12px; }
.format-toolbar .feature-note { padding: 0 16px; margin: 0; }
.color-label { display: flex; align-items: center; font-size: 12px; }
.color-label input { margin-left: 8px; width: 30px; height: 26px; padding: 0; border: 0; background: none; }
</style>
