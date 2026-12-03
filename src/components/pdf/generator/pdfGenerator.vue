<template>
  <section class="section-card">
    <div class="section-title">
      <div>
        <h3>示例 PDF 表单</h3>
        <p>原有文字只读，表单字段允许填写</p>
      </div>
    </div>
    <!-- 示例 PDF 的字段类型与分页开关区。 -->
    <div class="section-content">
      <div class="switch-grid">
        <label v-for="item in options" :key="item.key"
          ><span>{{ item.label }}</span
          ><el-switch :model-value="features[item.key]" :disabled="Boolean(settings)" @change="localFeatures[item.key] = $event" :aria-label="item.label"
        /></label>
      </div>
      <el-button type="primary" :loading="busy" @click="generateFile">生成并载入工作区</el-button>
    </div>
  </section>
</template>
<script setup>
import { computed, ref } from 'vue'
import { ElMessage } from 'element-plus'
import { createSamplePdf } from '../pdfModel.js'
const props = defineProps({ settings: { type: Object, default: null } })
const emit = defineEmits(['generated'])
const busy = ref(false)
// PDF 示例类型：textFields 为文字字段，checkbox 为确认项，dropdown 为选择项，multiPage 为附页。
const options = [
  { key: 'textFields', label: '文字表单字段' },
  { key: 'checkbox', label: '复选框' },
  { key: 'dropdown', label: '下拉选择' },
  { key: 'multiPage', label: '多页文档' },
]
const localFeatures = ref({ textFields: true, checkbox: true, dropdown: true, multiPage: true })
/** 生成内容以主控制面板为准，单独使用时仍支持组件内部配置。 */
const features = computed(() => Object.fromEntries(Object.entries(localFeatures.value).map(([key, value]) => [key, props.settings ? props.settings['sample' + key[0].toUpperCase() + key.slice(1)] !== false : value])))
/** 按用户配置生成 PDF 表单文件，交由工作区统一读取。 */
const generateFile = async () => {
  if (busy.value || props.settings?.sample === false) return
  const settings = props.settings
  busy.value = true
  try {
    const file = await createSamplePdf(features.value)
    if (settings === props.settings && props.settings?.sample !== false) emit('generated', { file, name: '合同示例.pdf' })
  } catch (error) {
    ElMessage.error(error.message)
  } finally {
    busy.value = false
  }
}
</script>
