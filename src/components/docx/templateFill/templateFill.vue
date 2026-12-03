<template>
  <section class="section-card">
    <!-- 模板文件和明确变量数据输入区。 -->
    <div class="section-title">
      <div>
        <h3>docxtemplater 模板填充</h3>
        <p>支持单值、数组循环和多行文字，沿用原项目的模板填充能力</p>
      </div>
    </div>
    <div class="section-content">
      <p class="feature-note">
        模板使用 {name}、{description}、{#items}{name}：{value}{/items}。生成的 DOCX 可继续标记和编辑。
      </p>
      <input ref="inputRef" type="file" class="file-input" accept=".docx" @change="readTemplate" />
      <el-button @click="inputRef.click()">选择模板</el-button
      ><el-button v-if="!settings || (settings.templateExample && settings.exportFile)" @click="createTemplate">创建示例模板</el-button
      ><span class="inline-status"> {{ templateName }}</span>
      <el-form label-position="top" style="margin-top: 16px"
        ><el-form-item label="模板数据（JSON）"
          ><el-input v-model="dataText" type="textarea" :rows="8" aria-label="模板JSON数据" /></el-form-item
      ></el-form>
      <templateImages :controlled="Boolean(settings)" v-model:images="images" v-model:enabled="imagesEnabled" @loading="imageBusy = $event" />
      <el-button type="primary" :loading="busy" :disabled="!templateFile || imageBusy" @click="fillTemplate"
        >填充并载入工作区</el-button
      >
    </div>
  </section>
</template>
<script setup>
import { computed, defineAsyncComponent, ref } from 'vue'
import { ElMessage } from 'element-plus'
const props = defineProps({ settings: { type: Object, default: null } })
const emit = defineEmits(['generated'])
const inputRef = ref()
const templateFile = ref(null)
const templateName = ref('尚未选择模板')
const busy = ref(false)
const imageBusy = ref(false)
const images = ref([]),
  localImagesEnabled = ref(false)
/** 图片模块由主面板控制；独立组件使用时保留本地开关。 */
const imagesEnabled = computed({ get: () => props.settings ? props.settings.templateImages : localImagesEnabled.value, set: (value) => { localImagesEnabled.value = value } })
const templateImages = defineAsyncComponent(() => import('../templateImages/templateImages.vue'))
const dataText = ref(
  JSON.stringify(
    {
      name: '天然气服务协议',
      description: '第一行合同说明\n第二行履约要求',
      items: [
        { name: '合同编号', value: 'HT-2026-001' },
        { name: '供应商', value: '示例供应商' },
      ],
    },
    null,
    2
  )
)
/** 读取用户选取的 DOCX 模板，不推测模板内字段。 */
const readTemplate = (event) => {
  const file = event.target.files[0]
  if (file) {
    templateFile.value = file
    templateName.value = file.name
  }
  event.target.value = ''
}
/** 生成包含单值、循环和多行占位符的可下载填充模板。 */
const createTemplate = async () => {
  if (busy.value || (props.settings && (!props.settings.exportFile || !props.settings.templateExample))) return
  const settings = props.settings
  busy.value = true
  try {
    const { Document, Paragraph, Packer } = await import('docx')
    const document = new Document({
      sections: [
        {
          children: ['{name}', '{description}', '{#items}', '{name}：{value}', '{/items}'].map(
            (text) => new Paragraph(text)
          ),
        },
      ],
    })
    templateFile.value = await Packer.toBlob(document)
    templateName.value = '变量示例模板.docx'
    const { downloadFile } = await import('../../../shared/downloadFile.js')
    if (settings === props.settings && props.settings?.exportFile !== false && props.settings?.templateExample !== false) downloadFile(templateFile.value, templateName.value)
  } catch (error) {
    ElMessage.error(error.message)
  } finally {
    busy.value = false
  }
}
/** 使用用户明确填写的 JSON 数据替换模板并载入生成结果。 */
const fillTemplate = async () => {
  if (busy.value || props.settings?.templater === false || !templateFile.value) return
  const settings = props.settings, template = templateFile.value
  busy.value = true
  try {
    const data = JSON.parse(dataText.value)
    if (!data || Array.isArray(data) || typeof data !== 'object') throw new Error('模板数据须为 JSON 对象')
    const [{ default: Docxtemplater }, { default: PizZip }] = await Promise.all([
      import('docxtemplater'),
      import('pizzip'),
    ])
    const modules = []
    // 仅在用户开启图片填充时加载模块，并严格使用文件名匹配图片。
    if (imagesEnabled.value) {
      const { default: ImageModule } = await import('docxtemplater-image-module-free')
      /** 查询模板明确引用的图片，不使用其他文件作为替代。 */
      const findImage = (value) => {
        const image = images.value.find((item) => item.id === value)
        if (!image) throw new Error(`未选择图片：${value}`)
        return image
      }
      modules.push(
        new ImageModule({
          getImage: (value) => findImage(value).bytes,
          getSize: (_image, value) => {
            const image = findImage(value)
            return [image.width, image.height]
          },
        })
      )
    }
    const document = new Docxtemplater(new PizZip(await templateFile.value.arrayBuffer()), {
      paragraphLoop: true,
      linebreaks: true,
      modules,
    })
    document.render(data)
    if (settings !== props.settings || template !== templateFile.value || props.settings?.templater === false) return
    emit('generated', {
      file: document
        .getZip()
        .generate({
          type: 'blob',
          mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        }),
      name: templateName.value.replace(/\.docx$/i, '_填充结果.docx'),
    })
  } catch (error) {
    ElMessage.error(
      `填充失败：${
        error.properties?.errors?.map((item) => item.properties.explanation).join('；') || error.message
      }`
    )
  } finally {
    busy.value = false
  }
}
</script>
