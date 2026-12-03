<template>
  <div>
    <!-- 模板图片独立配置区，变量值严格使用已选图片的标识。 -->
    <label class="image-switch">图片变量填充 <el-switch v-model="enabled" :disabled="controlled" aria-label="图片变量填充" /></label>
    <template v-if="enabled"
      ><input
        type="file"
        accept="image/png,image/jpeg"
        aria-label="选择模板图片"
        multiple
        :disabled="loading || busy"
        @change="loadImages"
      />
      <p class="feature-note">
        模板使用 {%image}，JSON 中写入 {"image":"图片文件名"}；循环图片同样按明确文件名匹配。
      </p>
      <div v-for="image in images" :key="image.id" class="image-config">
        <span>{{ image.id }}</span
        ><el-input-number
          :model-value="image.width"
          :min="10"
          :max="550"
          aria-label="图片宽度"
          @change="updateSize(image.id, 'width', $event)"
        /><span> × </span
        ><el-input-number
          :model-value="image.height"
          :min="10"
          :max="750"
          aria-label="图片高度"
          @change="updateSize(image.id, 'height', $event)"
        /><span> px</span>
      </div></template
    >
  </div>
</template>
<script setup>
import { computed, ref } from 'vue'
import { ElMessage } from 'element-plus'
const emit = defineEmits(['update:images', 'update:enabled', 'loading'])
const props = defineProps({ images: { type: Array, default: () => [] }, enabled: Boolean, loading: Boolean, controlled: Boolean })
const busy = ref(false)
/** 图片模块开关由调用方保存，组件关闭再打开时不丢失配置。 */
const enabled = computed({ get: () => props.enabled, set: (value) => emit('update:enabled', value) })
/** 返回指定图片的新尺寸，避免直接修改调用方传入的数组对象。 */
const updateSize = (id, dimension, value) => {
  if (!value) return
  emit(
    'update:images',
    props.images.map((image) => (image.id === id ? { ...image, [dimension]: value } : image))
  )
}
/** 等待全部图片读取完成后发布数据，避免原示例异步循环提前导出。 */
const loadImages = async (event) => {
  const files = Array.from(event.target.files)
  event.target.value = ''
  if (!files.length) return
  busy.value = true
  emit('loading', true)
  try {
    const images = await Promise.all(
      files.map(async (file) => {
        const bitmap = await createImageBitmap(file)
        const ratio = Math.min(1, 500 / bitmap.width, 600 / bitmap.height)
        const image = {
          id: file.name,
          bytes: await file.arrayBuffer(),
          width: Math.round(bitmap.width * ratio),
          height: Math.round(bitmap.height * ratio),
        }
        bitmap.close()
        return image
      })
    )
    emit('update:images', images)
  } catch (error) {
    ElMessage.error(`图片读取失败：${error.message}`)
  } finally {
    busy.value = false
    emit('loading', false)
  }
}
</script>
<style scoped>
.image-switch {
  display: flex;
  align-items: center;
  justify-content: space-between;
  max-width: 250px;
  margin-bottom: 12px;
  font-size: 13px;
}
.image-config {
  margin: 12px 0;
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  font-size: 12px;
}
.image-config > * {
  margin-right: 8px;
}
.image-config .el-input-number {
  width: 110px;
}
</style>
