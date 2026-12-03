<template>
  <section class="section-card">
    <!-- 模板权限标记区，沿用参考区域的默认锁定提示。 -->
    <div class="section-title">
      <div>
        <h3>区域权限标记</h3>
        <p>模板原有文字默认不可修改，无需标记；空白填写处可按需额外禁用。</p>
      </div>
      <el-tag type="danger" effect="plain">额外禁用 {{ regions.length }} 个</el-tag>
    </div>
    <div class="action-bar">
      <el-button
        v-if="settings.drawing"
        :type="mode === 'draw' ? 'danger' : 'default'"
        @click="mode = mode === 'draw' ? 'select' : 'draw'"
        >标记不可编辑区域</el-button
      >
      <el-button
        v-if="settings.textSelection"
        :type="mode === 'text' ? 'danger' : 'default'"
        @click="mode = mode === 'text' ? 'select' : 'text'"
        >选择文字标记禁用</el-button
      >
      <el-button v-if="settings.clearRegions" :disabled="!regions.length" @click="emit('update:regions', [])"
        >清空区域</el-button
      >
      <template v-if="settings.regionTransfer"><el-button @click="exportRegions">导出区域配置</el-button><el-button @click="regionInput.click()">导入区域配置</el-button><input ref="regionInput" class="file-input" type="file" accept=".json,application/json" aria-label="导入 DOCX 区域配置" @change="importRegions" /></template>
      <span class="inline-status"
        >共 {{ pages.length }} 页 ·
        {{
          mode === 'draw'
            ? '按住鼠标拖动框选'
            : mode === 'text'
            ? '选中原文后自动生成区域'
            : '点击区域可查看，拖动可移动'
        }}</span
      >
    </div>
    <div v-if="errorMessage" class="error-message" role="alert">{{ errorMessage }}</div>
    <div class="workbench-body" v-loading="busy">
      <div ref="viewportRef" class="document-viewport">
        <div
          ref="stageRef"
          class="marker-stage"
          :class="{ drawing: mode === 'draw' }"
          @pointerdown="startPointer"
          @pointermove="movePointer"
          @pointerup="finishPointer"
          @pointercancel="cancelPointer"
          @mouseup="markSelectedText"
        >
          <div ref="hostRef" class="docx-host"></div>
          <!-- 与文档共用坐标系的红色权限覆盖层。 -->
          <div
            v-for="region in regions"
            :key="region.id"
            class="mark-box"
            :class="{ selected: selectedId === region.id }"
            :style="getRegionStyle(region)"
            @pointerdown.stop="startMove($event, region)"
          >
            <span>{{ region.name }} · 不可编辑</span
            ><button
              v-if="settings.moveResize && selectedId === region.id"
              class="resize-handle"
              aria-label="调整区域大小"
              @pointerdown.stop="startResize($event, region)"
            ></button>
          </div>
          <div v-if="draftRegion" class="mark-box draft" :style="getRegionStyle(draftRegion)"></div>
        </div>
      </div>
      <!-- 已标记区域列表与配置区。 -->
      <aside v-if="showList" class="region-aside">
        <h4>区域编辑权限</h4>
        <p class="feature-note">以下为额外禁用区域</p>
        <el-empty v-if="!regions.length" description="原有文字无需特殊标记" :image-size="48" />
        <div v-for="region in regions" :key="region.id" class="region-item">
          <el-input :model-value="region.name" aria-label="区域名称" @input="updateName(region.id, $event)" />
          <p>第 {{ region.page + 1 }} 页 · {{ region.content || '空白区域' }}</p>
          <el-button v-if="settings.regionLocate !== false" size="small" @click="locateRegion(region)">定位</el-button
          ><el-button size="small" type="danger" text @click="removeRegion(region.id)">删除</el-button>
        </div>
      </aside>
    </div>
  </section>
</template>
<script setup>
import { nextTick, onBeforeUnmount, onMounted, ref, watch } from 'vue'
import { ElMessage } from 'element-plus'
import { downloadFile } from '../../../shared/downloadFile.js'
import { parseRegionFile, serializeRegionFile } from '../../../shared/regionFile.js'
import { renderDocx } from '../renderer/docxRenderer.js'
import { createRegion, normalizeRegion } from '../../../shared/regions.js'
const props = defineProps({
  file: Blob,
  regions: { type: Array, default: () => [] },
  showList: { type: Boolean, default: true },
  settings: {
    type: Object,
    default: () => ({ drawing: true, textSelection: true, moveResize: true, clearRegions: true }),
  },
})
const emit = defineEmits(['update:regions'])
const regionInput = ref()
const hostRef = ref()
const stageRef = ref()
const viewportRef = ref()
const pages = ref([])
const busy = ref(false)
const errorMessage = ref('')
// 标记模式：select 操作已有区域，draw 拖框，text 按文字视觉行标记。
const mode = ref('select')
const selectedId = ref('')
const draftRegion = ref(null)
let pointerAction = null
let renderVersion = 0
let resizeObserver
/** 下载当前模板的明确权限区域，方便复用同一版式配置。 */
const exportRegions = () => {
  if (!props.settings.regionTransfer) return
  try { downloadFile(new Blob([serializeRegionFile('docx', props.regions)], { type: 'application/json' }), 'DOCX区域配置.json') } catch (error) { ElMessage.error(error.message) }
}
/** 导入前校验实际页码，异步读取过期时不覆盖新文档。 */
const importRegions = async (event) => {
  const file = event.target.files[0], version = renderVersion; event.target.value = ''
  if (!file || !props.settings.regionTransfer) return
  try {
    if (file.size > 1024 * 1024) throw new Error('区域配置不能超过 1 MB')
    const regions = parseRegionFile(await file.text(), 'docx', { pageCount: pages.value.length })
    if (version === renderVersion && props.settings.regionTransfer) emit('update:regions', regions)
  } catch (error) { ElMessage.error(`区域导入失败：${error.message}`) }
}
/** 重新测量文档各页的实际位置，用于相对坐标覆盖层。 */
const measurePages = () => {
  if (!stageRef.value) return
  const stageRect = stageRef.value.getBoundingClientRect()
  pages.value = Array.from(hostRef.value.querySelectorAll('.marker-docx-wrapper > section')).map((page) => {
    const rect = page.getBoundingClientRect()
    return {
      left: rect.left - stageRect.left,
      top: rect.top - stageRect.top,
      width: rect.width,
      height: rect.height,
    }
  })
}
/** 隔离渲染容器和版本，避免快速切换文件时旧结果覆盖新文件。 */
const renderFile = async () => {
  const version = ++renderVersion
  busy.value = true
  errorMessage.value = ''
  try {
    const host = document.createElement('div')
    await renderDocx(props.file, host, 'marker-docx')
    if (version !== renderVersion) return
    hostRef.value.replaceChildren(...host.childNodes)
    await nextTick()
    measurePages()
  } catch (error) {
    if (version === renderVersion) errorMessage.value = `文档渲染失败：${error.message}`
  } finally {
    if (version === renderVersion) busy.value = false
  }
}
/** 将归一化区域转换为文档舞台中的样式位置。 */
const getRegionStyle = (region) => {
  const page = pages.value[region.page]
  return page
    ? {
        left: `${page.left + region.x * page.width}px`,
        top: `${page.top + region.y * page.height}px`,
        width: `${region.width * page.width}px`,
        height: `${region.height * page.height}px`,
      }
    : { display: 'none' }
}
/** 获取指针在舞台中的真实像素坐标。 */
const getPoint = (event) => {
  const rect = stageRef.value.getBoundingClientRect()
  return { x: event.clientX - rect.left, y: event.clientY - rect.top }
}
/** 在命中文档页面时开始创建新的禁用区域。 */
const startPointer = (event) => {
  if (mode.value !== 'draw' || event.button !== 0) return
  const point = getPoint(event)
  const page = pages.value.findIndex(
    (rect) =>
      point.x >= rect.left &&
      point.x <= rect.left + rect.width &&
      point.y >= rect.top &&
      point.y <= rect.top + rect.height
  )
  if (page < 0) return
  pointerAction = { type: 'draw', point, page }
  stageRef.value.setPointerCapture(event.pointerId)
  event.preventDefault()
}
/** 更新拖框、移动或缩放区域，同时限制在当前页面内。 */
const movePointer = (event) => {
  if (!pointerAction) return
  const point = getPoint(event),
    page = pages.value[pointerAction.page]
  const dx = (point.x - pointerAction.point.x) / page.width,
    dy = (point.y - pointerAction.point.y) / page.height
  if (pointerAction.type === 'draw') {
    draftRegion.value = normalizeRegion({
      page: pointerAction.page,
      x: (Math.min(point.x, pointerAction.point.x) - page.left) / page.width,
      y: (Math.min(point.y, pointerAction.point.y) - page.top) / page.height,
      width: Math.abs(dx),
      height: Math.abs(dy),
    })
  } else {
    const original = pointerAction.region
    const changed =
      pointerAction.type === 'move'
        ? {
            ...original,
            x: Math.min(1 - original.width, Math.max(0, original.x + dx)),
            y: Math.min(1 - original.height, Math.max(0, original.y + dy)),
          }
        : { ...original, width: original.width + dx, height: original.height + dy }
    emit(
      'update:regions',
      props.regions.map((region) => (region.id === original.id ? normalizeRegion(changed) : region))
    )
  }
}
/** 完成拖动，仅保存具有可见面积的额外禁用区域。 */
const finishPointer = () => {
  if (pointerAction?.type === 'draw' && draftRegion.value?.width > 0.005 && draftRegion.value?.height > 0.005)
    emit('update:regions', [
      ...props.regions,
      createRegion({ ...draftRegion.value, id: crypto.randomUUID() }, props.regions.length),
    ])
  cancelPointer()
}
/** 清理中断或已完成的拖动状态。 */
const cancelPointer = () => {
  pointerAction = null
  draftRegion.value = null
}
/** 选中红框并开始在原页面内移动。 */
const startMove = (event, region) => {
  selectedId.value = region.id
  if (!props.settings.moveResize) return
  mode.value = 'select'
  pointerAction = { type: 'move', page: region.page, point: getPoint(event), region: { ...region } }
  stageRef.value.setPointerCapture(event.pointerId)
  event.preventDefault()
}
/** 通过右下角拖动手柄调整禁用范围。 */
const startResize = (event, region) => {
  if (!props.settings.moveResize || props.settings.marking === false) return
  pointerAction = { type: 'resize', page: region.page, point: getPoint(event), region: { ...region } }
  stageRef.value.setPointerCapture(event.pointerId)
  event.preventDefault()
}
/** 将用户选中的文字按每个视觉行记录为精确禁用区域。 */
const markSelectedText = () => {
  if (!props.settings.textSelection || props.settings.marking === false || mode.value !== 'text') return
  const selection = window.getSelection()
  if (
    !selection?.rangeCount ||
    !hostRef.value.contains(selection.anchorNode) ||
    !hostRef.value.contains(selection.focusNode) ||
    selection.isCollapsed
  )
    return
  const content = selection.toString().trim(),
    stageRect = stageRef.value.getBoundingClientRect()
  const selectedRegions = Array.from(selection.getRangeAt(0).getClientRects())
    .filter((rect) => rect.width > 0 && rect.height > 0)
    .flatMap((rect) => {
      const x = rect.left - stageRect.left,
        y = rect.top - stageRect.top
      const pageIndex = pages.value.findIndex(
        (page) =>
          x + rect.width / 2 >= page.left &&
          x + rect.width / 2 <= page.left + page.width &&
          y + rect.height / 2 >= page.top &&
          y + rect.height / 2 <= page.top + page.height
      )
      if (pageIndex < 0) return []
      const page = pages.value[pageIndex]
      return [
        createRegion(
          {
            id: crypto.randomUUID(),
            page: pageIndex,
            x: (x - page.left) / page.width,
            y: (y - page.top) / page.height,
            width: rect.width / page.width,
            height: rect.height / page.height,
            source: 'text',
            content,
          },
          props.regions.length
        ),
      ]
    })
  emit('update:regions', [...props.regions, ...selectedRegions])
  selection.removeAllRanges()
}
/** 修改指定区域名称，不改变其权限范围。 */
const updateName = (id, name) =>
  emit(
    'update:regions',
    props.regions.map((region) => (region.id === id ? { ...region, name } : region))
  )
/** 删除用户选取的额外禁用区域。 */
const removeRegion = (id) =>
  emit(
    'update:regions',
    props.regions.filter((region) => region.id !== id)
  )
/** 将文档滚动至指定红框并突出当前选择。 */
const locateRegion = (region) => {
  selectedId.value = region.id
  const page = pages.value[region.page]
  if (page) viewportRef.value.scrollTop = page.top + region.y * page.height
}
/** 文件变化时重新渲染并清理未完成的标记动作。 */
watch(
  () => props.file,
  () => {
    cancelPointer()
    renderFile()
  }
)
/** 关闭当前标记能力时立即结束框选，避免隐藏入口后仍继续标记。 */
watch(
  () => [props.settings.drawing, props.settings.textSelection, props.settings.moveResize],
  () => {
    mode.value = 'select'
    cancelPointer()
  }
)
/** 组件挂载后渲染文档并监听版面尺寸变化。 */
onMounted(() => {
  renderFile()
  resizeObserver = new ResizeObserver(measurePages)
  resizeObserver.observe(hostRef.value)
})
/** 组件销毁时取消旧渲染并释放尺寸监听。 */
onBeforeUnmount(() => {
  renderVersion++
  resizeObserver?.disconnect()
})
</script>
<style scoped>
.marker-stage {
  position: relative;
  width: max-content;
  min-width: 100%;
}
.marker-stage.drawing {
  cursor: crosshair;
  user-select: none;
}
.mark-box {
  position: absolute;
  border: 1.5px solid #db5458;
  background: #db545812;
  cursor: move;
  z-index: 2;
}
.mark-box.selected {
  border-width: 2px;
  background: #db545825;
}
.mark-box span {
  position: absolute;
  top: -21px;
  left: -1px;
  background: #d64a50;
  color: #fff;
  font: 11px/20px 'Microsoft YaHei';
  white-space: nowrap;
  padding: 0 5px;
}
.draft {
  pointer-events: none;
}
.resize-handle {
  position: absolute;
  bottom: -5px;
  right: -5px;
  width: 12px;
  height: 12px;
  border: 1px solid #bd2c34;
  background: #fff;
  cursor: nwse-resize;
}
:deep(.marker-docx-wrapper) {
  padding: 0;
  background: transparent;
}
:deep(.marker-docx-wrapper > section) {
  margin-bottom: 20px;
}
</style>
