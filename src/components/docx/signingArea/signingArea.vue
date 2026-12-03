<template>
  <section class="section-card">
    <!-- 合同签署区域标记：在文档上拖框标记签署位置并绑定角色、类型与字段值，移植自合同管理平台。 -->
    <div class="section-title">
      <div>
        <h3>合同签署区域标记</h3>
        <p>拖框标记签名、盖章与日期位置，填写签署值后生成签署版文档</p>
      </div>
      <el-tag type="danger" effect="plain">已标记 {{ regions.length }} 处</el-tag>
    </div>
    <div class="action-bar">
      <el-button v-if="drawEnabled" :type="mode === 'draw' ? 'danger' : 'default'" @click="mode = mode === 'draw' ? 'select' : 'draw'">标记签署区域</el-button>
      <el-button v-if="textEnabled" :type="mode === 'text' ? 'danger' : 'default'" @click="mode = mode === 'text' ? 'select' : 'text'">选择文字标记</el-button>
      <el-button v-if="clearEnabled" :disabled="!regions.length" @click="regions = []">清空签署区域</el-button>
      <template v-if="transferEnabled"><el-button :disabled="!regions.length" @click="exportRegions">导出签署配置</el-button><el-button @click="regionInput.click()">导入签署配置</el-button><input ref="regionInput" class="file-input" type="file" accept=".json,application/json" aria-label="导入签署区域配置" @change="importRegions" /></template>
      <el-button type="primary" plain :loading="busy" :disabled="!regions.length" @click="generateSigned">生成签署版文档</el-button>
      <span class="inline-status">{{ mode === 'draw' ? '按住鼠标拖动框选签署位置' : mode === 'text' ? '选中原文后自动生成签署区域' : '点击区域可编辑，拖动可移动' }}</span>
    </div>
    <div v-if="errorMessage" class="error-message" role="alert">{{ errorMessage }}</div>
    <div class="workbench-body" v-loading="rendering">
      <div ref="viewportRef" class="document-viewport">
        <div ref="stageRef" class="marker-stage" :class="{ drawing: mode !== 'select' && (drawEnabled || textEnabled) }" @pointerdown="startPointer" @pointermove="movePointer" @pointerup="finishPointer" @pointercancel="cancelPointer" @mouseup="markSelectedText">
          <div ref="hostRef" class="docx-host"></div>
          <!-- 签署区域覆盖层：与文档共用坐标系，展示角色、类型与已填写的签署值。 -->
          <div v-for="region in regions" :key="region.id" class="sign-box" :class="{ selected: selectedId === region.id }" :style="getRegionStyle(region)" @pointerdown.stop="startMove($event, region)">
            <span class="sign-label">{{ region.role }}{{ region.signType === 'seal' && region.sealType ? region.sealType : typeLabel(region.signType) }}{{ region.value ? ` · ${region.value}` : '' }}</span>
            <button v-if="moveEnabled && selectedId === region.id" class="resize-handle" aria-label="调整签署区域大小" @pointerdown.stop="startResize($event, region)"></button>
          </div>
          <div v-if="draftRegion" class="sign-box draft" :style="getRegionStyle(draftRegion)"></div>
        </div>
      </div>
      <!-- 签署区域列表：角色、类型、字段名与签署值的编辑入口。 -->
      <aside class="region-aside">
        <h4>签署区域</h4>
        <p class="feature-note">签署值会写入文档元数据并随签署版导出</p>
        <el-empty v-if="!regions.length" description="拖框标记签署位置" :image-size="48" />
        <div v-for="region in regions" :key="region.id" class="region-item sign-item">
          <div class="sign-controls">
            <el-select :model-value="region.role" size="small" aria-label="签署角色" @change="updateRegion(region.id, { role: $event })">
              <el-option v-for="role in signingRoles" :key="role" :label="role" :value="role" />
            </el-select>
            <el-select :model-value="region.signType" size="small" aria-label="签署类型" @change="updateRegion(region.id, { signType: $event })">
              <el-option v-for="type in signingTypes" :key="type.value" :label="type.label" :value="type.value" />
            </el-select>
          </div>
          <el-select v-if="sealEnabled && region.signType === 'seal'" :model-value="region.sealType" size="small" clearable aria-label="印章类别" placeholder="印章类别（用印类别）" @change="updateRegion(region.id, { sealType: $event || '' })">
            <el-option v-for="seal in sealTypeOptions" :key="seal.value" :label="seal.label" :value="seal.value" />
          </el-select>
          <el-input :model-value="region.prop" size="small" aria-label="字段名" placeholder="字段名" @update:model-value="updateRegion(region.id, { prop: $event })" />
          <el-input :model-value="region.value" size="small" aria-label="签署值" placeholder="签署值（如公司全称、日期）" @update:model-value="updateRegion(region.id, { value: $event })" />
          <p>第 {{ region.page + 1 }} 页 · {{ region.prop || '未命名字段' }}</p>
          <div class="sign-actions">
            <el-button v-if="locateEnabled" size="small" @click="locateRegion(region)">定位</el-button><el-button size="small" type="danger" text @click="removeRegion(region.id)">删除</el-button>
          </div>
        </div>
      </aside>
    </div>
  </section>
</template>
<script setup>
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from 'vue'
import { ElMessage } from 'element-plus'
import { downloadFile } from '../../../shared/downloadFile.js'
import { parseRegionFile, serializeRegionFile } from '../../../shared/regionFile.js'
import { createRegion, normalizeRegion } from '../../../shared/regions.js'
import { renderDocx } from '../renderer/docxRenderer.js'
import { embedTemplateRegions, signingRoles, signingTypes, getSigningTypeLabel, sealTypeOptions } from '../contractTemplate/contractTemplateModel.js'
const props = defineProps({
  file: Blob,
  fileName: { type: String, default: '合同模板.docx' },
  settings: { type: Object, default: null },
})
const emit = defineEmits(['generated'])
const regionInput = ref()
const hostRef = ref()
const stageRef = ref()
const viewportRef = ref()
const pages = ref([])
const rendering = ref(false)
const busy = ref(false)
const errorMessage = ref('')
const regions = ref([])
const mode = ref('select')
const selectedId = ref('')
const draftRegion = ref(null)
let pointerAction = null
let renderVersion = 0
let resizeObserver
/** 签署标记子能力由控制面板控制；独立使用时全部可用。 */
const drawEnabled = computed(() => !props.settings || props.settings.signingDraw !== false)
const textEnabled = computed(() => !props.settings || props.settings.signingText !== false)
const moveEnabled = computed(() => !props.settings || props.settings.signingMove !== false)
const clearEnabled = computed(() => !props.settings || props.settings.signingClear !== false)
const transferEnabled = computed(() => !props.settings || props.settings.signingTransfer !== false)
const locateEnabled = computed(() => !props.settings || props.settings.signingLocate !== false)
const sealEnabled = computed(() => !props.settings || props.settings.signingSealTypes !== false)
const typeLabel = (value) => getSigningTypeLabel(value)
/** 生成默认字段名：盖章带印章类别时以类别命名，同页同名时追加序号保证唯一。 */
const buildRegionProp = (role, signType, index, sealType = '') => {
  const typeText = signType === 'seal' && sealType ? sealType : getSigningTypeLabel(signType)
  return `${role}${typeText}${index > 0 ? index + 1 : ''}`
}
/** 下载当前签署区域配置，字段与坐标经过同一校验可回读。 */
const exportRegions = () => {
  if (!transferEnabled.value || !regions.value.length) return
  try {
    downloadFile(new Blob([serializeRegionFile('docx', regions.value)], { type: 'application/json' }), '合同签署区域配置.json')
  } catch (error) { ElMessage.error(error.message) }
}
/** 导入签署配置前校验页码与字段，异步读取过期时不覆盖当前文档。 */
const importRegions = async (event) => {
  const file = event.target.files[0], version = renderVersion
  event.target.value = ''
  if (!file || !transferEnabled.value) return
  try {
    if (file.size > 1024 * 1024) throw new Error('签署配置不能超过 1 MB')
    const imported = parseRegionFile(await file.text(), 'docx', { pageCount: pages.value.length })
    if (version === renderVersion && transferEnabled.value) regions.value = imported
  } catch (error) { ElMessage.error(`签署配置导入失败：${error.message}`) }
}
/** 重新测量文档各页的实际位置，用于相对坐标覆盖层。 */
const measurePages = () => {
  if (!stageRef.value) return
  const stageRect = stageRef.value.getBoundingClientRect()
  pages.value = Array.from(hostRef.value.querySelectorAll('.marker-docx-wrapper > section')).map((page) => {
    const rect = page.getBoundingClientRect()
    return { left: rect.left - stageRect.left, top: rect.top - stageRect.top, width: rect.width, height: rect.height }
  })
}
/** 隔离渲染容器和版本，避免快速切换文件时旧结果覆盖新文件。 */
const renderFile = async () => {
  const version = ++renderVersion
  rendering.value = true
  errorMessage.value = ''
  regions.value = []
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
    if (version === renderVersion) rendering.value = false
  }
}
/** 将归一化区域转换为文档舞台中的样式位置。 */
const getRegionStyle = (region) => {
  const page = pages.value[region.page]
  return page
    ? { left: `${page.left + region.x * page.width}px`, top: `${page.top + region.y * page.height}px`, width: `${region.width * page.width}px`, height: `${region.height * page.height}px` }
    : { display: 'none' }
}
/** 获取指针在舞台中的真实像素坐标。 */
const getPoint = (event) => {
  const rect = stageRef.value.getBoundingClientRect()
  return { x: event.clientX - rect.left, y: event.clientY - rect.top }
}
/** 在命中文档页面时开始创建新的签署区域。 */
const startPointer = (event) => {
  if (mode.value !== 'draw' || !drawEnabled.value || event.button !== 0) return
  const point = getPoint(event)
  const page = pages.value.findIndex((rect) => point.x >= rect.left && point.x <= rect.left + rect.width && point.y >= rect.top && point.y <= rect.top + rect.height)
  if (page < 0) return
  pointerAction = { type: 'draw', point, page }
  stageRef.value.setPointerCapture(event.pointerId)
  event.preventDefault()
}
/** 更新拖框、移动或缩放区域，同时限制在当前页面内。 */
const movePointer = (event) => {
  if (!pointerAction) return
  const point = getPoint(event), page = pages.value[pointerAction.page]
  const dx = (point.x - pointerAction.point.x) / page.width, dy = (point.y - pointerAction.point.y) / page.height
  if (pointerAction.type === 'draw') {
    draftRegion.value = normalizeRegion({ page: pointerAction.page, x: (Math.min(point.x, pointerAction.point.x) - page.left) / page.width, y: (Math.min(point.y, pointerAction.point.y) - page.top) / page.height, width: Math.abs(dx), height: Math.abs(dy) })
  } else {
    const original = pointerAction.region
    const changed = pointerAction.type === 'move'
      ? { ...original, x: Math.min(1 - original.width, Math.max(0, original.x + dx)), y: Math.min(1 - original.height, Math.max(0, original.y + dy)) }
      : { ...original, width: original.width + dx, height: original.height + dy }
    regions.value = regions.value.map((region) => (region.id === original.id ? normalizeRegion(changed) : region))
  }
}
/** 完成拖动，仅保存具有可见面积的签署区域并绑定默认角色与类型。 */
const finishPointer = () => {
  if (pointerAction?.type === 'draw' && draftRegion.value?.width > 0.005 && draftRegion.value?.height > 0.005 && drawEnabled.value) {
    const role = signingRoles[0], signType = signingTypes[0].value
    const sameKind = regions.value.filter((region) => region.role === role && region.signType === signType).length
    const region = createRegion({
      ...draftRegion.value,
      id: crypto.randomUUID(),
      role,
      signType,
      sealType: '',
      prop: buildRegionProp(role, signType, sameKind),
      source: 'draw',
    }, regions.value.length)
    regions.value = [...regions.value, region]
    selectedId.value = region.id
  }
  cancelPointer()
}
/** 清理中断或已完成的拖动状态。 */
const cancelPointer = () => { pointerAction = null; draftRegion.value = null }
/** 选中签署区域并开始在原页面内移动。 */
const startMove = (event, region) => {
  selectedId.value = region.id
  if (!moveEnabled.value) return
  mode.value = 'select'
  pointerAction = { type: 'move', page: region.page, point: getPoint(event), region: { ...region } }
  stageRef.value.setPointerCapture(event.pointerId)
  event.preventDefault()
}
/** 通过右下角拖动手柄调整签署范围。 */
const startResize = (event, region) => {
  if (!moveEnabled.value) return
  pointerAction = { type: 'resize', page: region.page, point: getPoint(event), region: { ...region } }
  stageRef.value.setPointerCapture(event.pointerId)
  event.preventDefault()
}
/** 更新区域的签署属性，角色、类型或印章类别变化时同步默认字段名。 */
const updateRegion = (id, changes) => {
  regions.value = regions.value.map((region) => {
    if (region.id !== id) return region
    const next = { ...region, ...changes }
    if (changes.role !== undefined || changes.signType !== undefined || changes.sealType !== undefined) {
      const sameKind = regions.value.filter((item) => item.id !== id && item.role === next.role && item.signType === next.signType && (next.signType !== 'seal' || item.sealType === next.sealType)).length
      next.prop = buildRegionProp(next.role, next.signType, sameKind, next.sealType)
    }
    return next
  })
}
const removeRegion = (id) => { regions.value = regions.value.filter((region) => region.id !== id) }
/** 将用户选中的原文按视觉行生成签署区域，沿用默认角色与类型并记录原文内容。 */
const markSelectedText = () => {
  if (!textEnabled.value || mode.value !== 'text') return
  const selection = window.getSelection()
  if (!selection?.rangeCount || !hostRef.value.contains(selection.anchorNode) || !hostRef.value.contains(selection.focusNode) || selection.isCollapsed) return
  const content = selection.toString().trim(), stageRect = stageRef.value.getBoundingClientRect()
  const role = signingRoles[0], signType = signingTypes[0].value
  const created = []
  Array.from(selection.getRangeAt(0).getClientRects())
    .filter((rect) => rect.width > 0 && rect.height > 0)
    .forEach((rect) => {
      const x = rect.left - stageRect.left, y = rect.top - stageRect.top
      const pageIndex = pages.value.findIndex((page) => x + rect.width / 2 >= page.left && x + rect.width / 2 <= page.left + page.width && y + rect.height / 2 >= page.top && y + rect.height / 2 <= page.top + page.height)
      if (pageIndex < 0) return
      const page = pages.value[pageIndex]
      created.push(createRegion({
        id: crypto.randomUUID(),
        page: pageIndex,
        x: (x - page.left) / page.width,
        y: (y - page.top) / page.height,
        width: rect.width / page.width,
        height: rect.height / page.height,
        role,
        signType,
        sealType: '',
        prop: buildRegionProp(role, signType, regions.value.length + created.length),
        source: 'text',
        content,
      }, regions.value.length + created.length))
    })
  if (created.length) {
    regions.value = [...regions.value, ...created]
    selectedId.value = created[created.length - 1].id
    ElMessage.success(`已按选中文字标记 ${created.length} 处签署区域`)
  }
  selection.removeAllRanges()
}
/** 将文档滚动至指定签署区域并突出当前选择。 */
const locateRegion = (region) => {
  selectedId.value = region.id
  const page = pages.value[region.page]
  if (page) viewportRef.value.scrollTop = page.top + region.y * page.height
}
/** 将签署区域与填写值嵌入文档元数据，生成签署版并交由工作区载入。 */
const generateSigned = async () => {
  if (busy.value || !regions.value.length) return
  busy.value = true
  errorMessage.value = ''
  try {
    const name = props.fileName.replace(/\.docx$/i, '')
    const document = await embedTemplateRegions(props.file, regions.value, `${name}-签署版.docx`)
    emit('generated', { file: document, name: `${name}-签署版.docx` })
    ElMessage.success('签署版文档已生成')
  } catch (error) {
    errorMessage.value = `签署版生成失败：${error.message}`
  } finally {
    busy.value = false
  }
}
/** 文件变化时重新渲染并清理未完成的标记动作。 */
watch(() => props.file, () => { cancelPointer(); renderFile() })
/** 关闭标记能力时立即结束拖框或选字模式，避免隐藏入口后仍继续标记。 */
watch([drawEnabled, moveEnabled, textEnabled], () => { mode.value = 'select'; cancelPointer() })
/** 组件挂载后渲染文档并监听版面尺寸变化。 */
onMounted(() => {
  renderFile()
  resizeObserver = new ResizeObserver(measurePages)
  resizeObserver.observe(hostRef.value)
})
/** 组件销毁时取消旧渲染并释放尺寸监听。 */
onBeforeUnmount(() => { renderVersion++; resizeObserver?.disconnect() })
</script>
<style scoped>
.marker-stage { position: relative; width: max-content; min-width: 100%; }
.marker-stage.drawing { cursor: crosshair; user-select: none; }
.sign-box { position: absolute; border: 1.5px solid #2f6fbf; background: #2f6fbf14; cursor: move; z-index: 2; }
.sign-box.selected { border-width: 2px; background: #2f6fbf28; }
.sign-label { position: absolute; top: -21px; left: -1px; background: #2f6fbf; color: #fff; font: 11px/20px 'Microsoft YaHei'; white-space: nowrap; padding: 0 5px; max-width: 260px; overflow: hidden; text-overflow: ellipsis; }
.draft { pointer-events: none; }
.resize-handle { position: absolute; bottom: -5px; right: -5px; width: 12px; height: 12px; border: 1px solid #1d4ed8; background: #fff; cursor: nwse-resize; }
.sign-item { display: grid; }
.sign-item > * + * { margin-top: 6px; }
.sign-controls { display: flex; }
.sign-controls > :first-child { flex: 1; margin-right: 6px; }
.sign-actions { display: flex; justify-content: flex-end; }
:deep(.marker-docx-wrapper) { padding: 0; background: transparent; }
:deep(.marker-docx-wrapper > section) { margin-bottom: 20px; }
</style>
