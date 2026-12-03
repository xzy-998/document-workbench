<template>
  <section class="section-card">
    <!-- 文档生成数据与样式配置区。 -->
    <div class="section-title">
      <div>
        <h3>docx.js 文档生成</h3>
        <p>把原来隐藏在代码里的能力变成可操作的开关</p>
      </div>
    </div>
    <div class="section-content">
      <el-form label-position="top">
        <div class="form-row">
          <el-form-item label="文档标题"><el-input v-model="form.title" /></el-form-item
          ><el-form-item label="合同编号"><el-input v-model="form.contractNo" /></el-form-item
          ><el-form-item label="甲方"><el-input v-model="form.partyA" /></el-form-item>
        </div>
        <div class="form-row">
          <el-form-item label="正文字体"
            ><el-select v-model="form.font"
              ><el-option
                v-for="font in ['宋体', '仿宋', '微软雅黑']"
                :key="font"
                :value="font" /></el-select></el-form-item
          ><el-form-item label="字号"
            ><el-input-number v-model="form.fontSize" :min="8" :max="36" /></el-form-item
          ><el-form-item label="插入图片（PNG/JPEG）"
            ><input type="file" accept="image/png,image/jpeg" aria-label="文档插入图片" @change="readImage"
          /></el-form-item>
        </div>
        <el-form-item label="合同正文"
          ><el-input v-model="form.description" type="textarea" :rows="3"
        /></el-form-item>
      </el-form>
      <!-- 生成能力开关区，每个开关直接控制输出文档结构。 -->
      <div class="switch-grid">
        <label v-for="item in featureOptions" :key="item.key"
          ><span>{{ item.label }}</span
          ><el-switch :model-value="features[item.key]" :disabled="Boolean(settings)" @change="localFeatures[item.key] = $event" :aria-label="item.label"
        /></label>
      </div>
      <p class="feature-note">
        空白单元格和下划线可在正文编辑区填写。图片开关开启后，选取的图片才会写入文档；目录需在 Word 中更新。
      </p>
      <el-button type="primary" :loading="busy" @click="generateFile">生成并载入工作区</el-button>
    </div>
  </section>
</template>
<script setup>
import { computed, ref } from 'vue'
import { ElMessage } from 'element-plus'
import { generateDocument } from './docxGenerator.js'
const props = defineProps({ settings: { type: Object, default: null } })
const emit = defineEmits(['generated'])
const busy = ref(false)
const image = ref(null)
const form = ref({
  title: '天然气销售合同',
  contractNo: 'HT-2026-001',
  partyA: '上海燃气示例公司',
  font: '宋体',
  fontSize: 12,
  description:
    '双方按照平等、自愿、诚信原则，就天然气销售及相关服务达成以下协议。合同原有文字默认保护，可填写空白处。',
})
// 文档生成能力映射：每个值决定对应结构是否写入 DOCX。
const featureOptions = [
  { key: 'header', label: '页眉' },
  { key: 'footer', label: '页脚与页码' },
  { key: 'headings', label: '多级标题' },
  { key: 'toc', label: '自动目录' },
  { key: 'textStyles', label: '丰富字符样式' },
  { key: 'tables', label: '表格与空白填写项' },
  { key: 'mergedCells', label: '合并单元格' },
  { key: 'lists', label: '编号与项目列表' },
  { key: 'hyperlinks', label: '外部超链接' },
  { key: 'bookmarks', label: '书签与内部跳转' },
  { key: 'images', label: '图片' },
  { key: 'pageBreak', label: '分页符' },
  { key: 'landscape', label: '横向页面' },
]
const localFeatures = ref(
  Object.fromEntries(featureOptions.map((item) => [item.key, !['toc', 'landscape'].includes(item.key)]))
)
/** 生成内容以主控制面板为准，单独使用时仍支持组件内部配置。 */
const features = computed(() => Object.fromEntries(Object.entries(localFeatures.value).map(([key, value]) => [key, props.settings ? props.settings['generator' + key[0].toUpperCase() + key.slice(1)] !== false : value])))
/** 读取插入图片并按文档可用宽度等比缩放。 */
const readImage = async (event) => {
  const file = event.target.files[0]
  if (!file) return
  try {
    const bitmap = await createImageBitmap(file)
    const ratio = Math.min(1, 460 / bitmap.width, 300 / bitmap.height)
    image.value = {
      bytes: await file.arrayBuffer(),
      width: Math.round(bitmap.width * ratio),
      height: Math.round(bitmap.height * ratio),
    }
    bitmap.close()
  } catch {
    ElMessage.error('图片读取失败，请选择 PNG 或 JPEG 文件')
  }
}
/** 生成合同文档并将同一文件传给权限与编辑工作区。 */
const generateFile = async () => {
  if (busy.value || props.settings?.generator === false) return
  const settings = props.settings
  busy.value = true
  try {
    const file = await generateDocument(form.value, features.value, image.value)
    if (settings !== props.settings || props.settings?.generator === false) return
    emit('generated', {
      file,
      name: `${form.value.title || '合同示例'}.docx`,
    })
  } catch (error) {
    ElMessage.error(`生成失败：${error.message}`)
  } finally {
    busy.value = false
  }
}
</script>
