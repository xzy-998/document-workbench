<template>
  <section class="section-card">
    <div class="section-title">
      <div>
        <h3>示例工作簿生成</h3>
        <p>生成可填写的合同模板与金额明细工作表</p>
      </div>
    </div>
    <!-- 工作簿内容由控制面板设置，单独使用时支持就地调整。 -->
    <div class="section-content">
      <div class="switch-grid">
        <label v-for="item in options" :key="item.key"
          ><span>{{ item.label }}</span
          ><el-switch :model-value="features[item.key]" :disabled="Boolean(settings)" @change="localFeatures[item.key] = $event" :aria-label="item.label"
        /></label>
      </div>
      <el-button type="primary" :loading="busy" @click="generateWorkbook">生成并载入工作区</el-button>
    </div>
  </section>
</template>
<script setup>
import { computed, ref } from 'vue'
import { ElMessage } from 'element-plus'
import { createSampleWorkbook } from '../sheetModel.js'
const props = defineProps({ settings: { type: Object, default: null } })
const emit = defineEmits(['generated'])
const busy = ref(false)
// 示例能力映射：styles 为样式，merges 为合并，multiSheet 为多表，formulas 为公式，numbers 为数值格式。
const options = [
  { key: 'styles', label: '表头、字体与边框' },
  { key: 'merges', label: '合并单元格' },
  { key: 'multiSheet', label: '多工作表' },
  { key: 'formulas', label: '公式示例' },
  { key: 'numbers', label: '金额数字格式' },
]
const localFeatures = ref({ styles: true, merges: true, multiSheet: true, formulas: true, numbers: true })
/** 生成内容以主控制面板为准，单独使用时仍支持组件内部配置。 */
const features = computed(() => Object.fromEntries(Object.entries(localFeatures.value).map(([key, value]) => [key, props.settings ? props.settings['sample' + key[0].toUpperCase() + key.slice(1)] !== false : value])))
/** 将用户选择的示例能力交给工作簿生成器。 */
const generateWorkbook = async () => {
  if (busy.value || props.settings?.sample === false) return
  const settings = props.settings
  busy.value = true
  try {
    const result = await createSampleWorkbook(features.value)
    if (settings === props.settings && props.settings?.sample !== false) emit('generated', result)
  } catch (error) {
    ElMessage.error(error.message)
  } finally {
    busy.value = false
  }
}
</script>
