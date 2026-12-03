<template>
  <section class="section-card">
    <!-- 合同正文编辑区：模板文字默认不可修改，填写值独立保存。 -->
    <div class="section-title">
      <div>
        <h3>合同正文编辑</h3>
        <p>
          {{
            settings.lockOriginal
              ? '原有文字默认不可修改，可填写空白处'
              : '已关闭原文保护，点击文字或空白处进行编辑'
          }}
        </p>
      </div>
      <span class="inline-status">{{ Object.keys(values).length }} 处修改</span>
    </div>
    <div class="action-bar">
      <template v-if="settings.history"><el-button :disabled="!canUndo || !settings.editing" @click="restoreHistory('undo')">撤销</el-button><el-button :disabled="!canRedo || !settings.editing" @click="restoreHistory('redo')">重做</el-button></template>
      <el-select v-if="settings.pasteSource" v-model="pasteMode" aria-label="粘贴方式" style="width: 150px"><el-option label="保留源格式" value="source" /><el-option label="只保留文本" value="text" /></el-select>
    </div>
    <formatToolbar
      v-if="settings.formatting"
      :selected-field="selectedKey"
      :settings="settings"
      :format="formats[selectedKey]"
      @format="applyFormat"
    />
    <div v-if="errorMessage" class="error-message" role="alert">{{ errorMessage }}</div>
    <div class="workbench-body" v-loading="busy">
      <div ref="viewportRef" class="document-viewport" @scroll="syncScroll">
        <div
          ref="hostRef"
          class="editor-host"
          @input="saveInput"
          @focusin="selectField"
          @beforeinput="protectInput"
          @paste="pasteText"
          @cut="protectInput"
          @keydown="handleKeydown"
          @compositionstart="composing = true"
          @compositionend="finishComposition"
          @drop.prevent
        ></div>
      </div>
      <!-- 编辑状态说明区。 -->
      <aside class="region-aside">
        <h4>填写提示</h4>
        <p class="feature-note">
          蓝色底线处允许输入。红色区域内的填写项已额外禁用。输入内容会实时进入预览，导出时保留原 DOCX 结构。
        </p>
        <el-button v-if="settings.resetChanges" :disabled="!Object.keys(values).length" @click="clearChanges"
          >重置填写</el-button
        >
        <p class="feature-note" style="margin-top: 14px">
          共 {{ blankCount }} 个空白填写项。关闭原文保护后可修改正文文字。
        </p>
      </aside>
    </div>
  </section>
</template>
<script setup>
import {
  computed,
  defineAsyncComponent,
  markRaw,
  nextTick,
  onBeforeUnmount,
  onMounted,
  ref,
  watch,
} from 'vue'
import { mountDocumentFields, prepareEditableDocument, renderDocx } from '../renderer/docxRenderer.js'
import { ElMessage } from 'element-plus'
import { createEditHistory } from '../../../shared/editHistory.js'
import { readFormattedRuns, sanitizePastedHtml } from './editorClipboard.js'
import { isPointInRegion } from '../../../shared/regions.js'
const formatToolbar = defineAsyncComponent(() => import('../formatToolbar/formatToolbar.vue'))
const props = defineProps({
  file: Blob,
  regions: { type: Array, default: () => [] },
  settings: { type: Object, required: true },
  values: { type: Object, default: () => ({}) },
  formats: { type: Object, default: () => ({}) },
})
const emit = defineEmits(['update:values', 'update:formats', 'ready', 'preview', 'scroll'])
const hostRef = ref(),
  viewportRef = ref()
const fields = ref([]),
  selectedKey = ref(''),
  busy = ref(false),
  errorMessage = ref('')
let renderVersion = 0
let resizeObserver
const originalParagraphStyles = new WeakMap()
const pasteMode = ref('source'), composing = ref(false), historyVersion = ref(0)
const current = ref({ values: { ...props.values }, formats: { ...props.formats } })
const history = createEditHistory(current.value)
/** 响应式读取历史记录可用状态。 */
const canUndo = computed(() => { historyVersion.value; return history.canUndo })
/** 响应式读取当前文档能否重做。 */
const canRedo = computed(() => { historyVersion.value; return history.canRedo })
/** 同步一次完整编辑快照，避免输入后立即操作时读取尚未更新的属性。 */
const publishChanges = (snapshot, record = true) => {
  current.value = snapshot
  if (record && props.settings.history) history.push(snapshot)
  historyVersion.value++
  emit('update:values', snapshot.values); emit('update:formats', snapshot.formats)
}
/** 只在编辑与历史能力均开放时执行撤销重做。 */
const restoreHistory = async (action) => {
  if (!props.settings.editing || !props.settings.history) return
  publishChanges(history[action](), false)
  await nextTick(); syncFieldData(true)
}
/** 中文输入法组合完成后再保存完整字符，防止中间态进入撤销记录。 */
const finishComposition = (event) => { composing.value = false; saveInput(event) }
/** 键盘操作执行相同权限检查，不绕过已关闭的历史或格式能力。 */
const handleKeydown = (event) => {
  if (!(event.ctrlKey || event.metaKey)) return
  const key = event.key.toLowerCase()
  if (key === 'z' || key === 'y') { event.preventDefault(); if (props.settings.history) restoreHistory(key === 'y' || event.shiftKey ? 'redo' : 'undo') }
  if (['b', 'i', 'u'].includes(key)) {
    event.preventDefault()
    if (props.settings.formatting) { const formatKey = { b: 'bold', i: 'italic', u: 'underline' }[key]; applyFormat({ [formatKey]: !current.value.formats[selectedKey.value]?.[formatKey] }) }
  }
}
/** 统计模板中的空白填写项。 */
const blankCount = computed(() => fields.value.filter((field) => field.blank).length)
/** 判断填写字段中心是否位于同页额外禁用区域中。 */
const isFieldLocked = (element) => {
  const pages = Array.from(hostRef.value.querySelectorAll('.editor-docx-wrapper > section'))
  const pageIndex = pages.findIndex((page) => page.contains(element))
  if (pageIndex < 0) return true
  const pageRect = pages[pageIndex].getBoundingClientRect(),
    rect = element.getBoundingClientRect()
  return props.regions.some(
    (region) =>
      region.page === pageIndex &&
      isPointInRegion(
        region,
        (rect.left + rect.width / 2 - pageRect.left) / pageRect.width,
        (rect.top + rect.height / 2 - pageRect.top) / pageRect.height
      )
  )
}
/** 应用原文保护和额外禁用规则，不允许编辑字段以外的文档结构。 */
const updatePermissions = () => {
  if (!hostRef.value) return
  hostRef.value.querySelectorAll('[data-field-key]').forEach((element) => {
    const field = fields.value.find((item) => item.key === element.dataset.fieldKey)
    const locked =
      !props.settings.editing || (props.settings.lockOriginal && !field?.blank && !(props.settings.redTextEditing && field?.red)) || isFieldLocked(element)
    element.contentEditable = String(!locked)
    element.dataset.locked = String(locked)
    element.setAttribute('tabindex', locked ? '-1' : '0')
    element.setAttribute('aria-label', locked ? '模板只读内容' : '可填写内容')
  })
  updatePreview()
}
/** 复制当前版式生成只读预览，避免预览中的文字再次编辑。 */
const updatePreview = () => {
  if (!hostRef.value) return
  const clone = hostRef.value.cloneNode(true)
  clone.querySelectorAll('[contenteditable]').forEach((element) => {
    element.removeAttribute('contenteditable')
    element.removeAttribute('tabindex')
    element.removeAttribute('data-locked')
  })
  emit('preview', clone.innerHTML)
}
/** 文件变化时准备原 XML 并渲染可填写字段，过期结果不回写。 */
const renderFile = async () => {
  const version = ++renderVersion
  current.value = { values: { ...props.values }, formats: { ...props.formats } }; history.reset(current.value); historyVersion.value++
  busy.value = true
  errorMessage.value = ''
  try {
    const prepared = await prepareEditableDocument(props.file),
      host = document.createElement('div')
    await renderDocx(prepared.previewFile, host, 'editor-docx')
    mountDocumentFields(host, prepared.fields)
    if (version !== renderVersion) return
    fields.value = prepared.fields.map(({ key, blank, value, red }) => ({ key, blank, value, red }))
    hostRef.value.replaceChildren(...host.childNodes)
    // 红字按模板实际继承颜色捕获一次，用户后来改成红色不改变原文权限。
    hostRef.value.querySelectorAll('[data-field-key]').forEach(element => {
      const field = fields.value.find(item => item.key === element.dataset.fieldKey), color = getComputedStyle(element).color.match(/\d+/g)?.map(Number)
      if (field && color?.length >= 3 && color[0] > 140 && color[0] > color[1] * 1.4 && color[0] > color[2] * 1.4) field.red = true
    })
    hostRef.value.querySelectorAll('[data-field-key]').forEach((element) => {
      if (Object.hasOwn(props.values, element.dataset.fieldKey))
        element.textContent = props.values[element.dataset.fieldKey]
    })
    await nextTick()
    syncFieldData()
    updatePermissions()
    emit('ready', markRaw(prepared))
  } catch (error) {
    if (version === renderVersion) errorMessage.value = `正文编辑区生成失败：${error.message}`
  } finally {
    if (version === renderVersion) busy.value = false
  }
}
/** 在输入前重新验证权限，禁止绕过红框或模板保护。 */
const protectInput = (event) => {
  const field = event.target.closest('[data-field-key]')
  const selection = window.getSelection(), range = selection?.rangeCount ? selection.getRangeAt(0) : null
  if (!props.settings.editing || !field || field.dataset.locked === 'true' || (range && (!field.contains(range.startContainer) || !field.contains(range.endContainer)))) event.preventDefault()
}
/** 保存安全的文字及字符格式，中文组合中间态不进入历史记录。 */
const saveInput = (event) => {
  if (composing.value || !props.settings.editing) return
  const field = event.target.closest('[data-field-key]')
  if (!field || field.dataset.locked === 'true') return
  const key = field.dataset.fieldKey, runs = readFormattedRuns(field)
  publishChanges({ values: { ...current.value.values, [key]: runs.map(item => item.text).join('') }, formats: { ...current.value.formats, [key]: { ...current.value.formats[key], runs } } })
  updatePreview()
}
/** 记录当前可填写字段，用于后续格式操作。 */
const selectField = (event) => {
  const field = event.target.closest('[data-field-key]')
  if (field?.dataset.locked === 'false') selectedKey.value = field.dataset.fieldKey
}
/** 粘贴时保留允许的字符样式，选区不得跨出当前可编辑字段。 */
const pasteText = (event) => {
  event.preventDefault()
  const field = event.target.closest('[data-field-key]'), selection = window.getSelection()
  if (!props.settings.editing || !field || field.dataset.locked === 'true' || !selection?.rangeCount) return
  const range = selection.getRangeAt(0)
  if (!field.contains(range.startContainer) || !field.contains(range.endContainer)) return
  range.deleteContents()
  const html = props.settings.pasteSource && pasteMode.value === 'source' ? event.clipboardData.getData('text/html') : ''
  let lastNode
  if (html) {
    const holder = document.createElement('template'); holder.innerHTML = sanitizePastedHtml(html)
    lastNode = holder.content.lastChild; range.insertNode(holder.content)
  } else { lastNode = document.createTextNode(event.clipboardData.getData('text/plain')); range.insertNode(lastNode) }
  if (lastNode) range.setStartAfter(lastNode)
  range.collapse(true); selection.removeAllRanges(); selection.addRange(range)
  saveInput({ target: field })
}
/** 给选中的填写项应用明确格式，并在导出时写回 Word 运行属性。 */
const applyFormat = (change) => {
  if (!props.settings.editing || !props.settings.formatting || !selectedKey.value) return
  const element = hostRef.value.querySelector(`[data-field-key="${selectedKey.value}"]`)
  if (!element || element.dataset.locked === 'true') return
  if (!props.settings.fontFamily && ['fontFamily', 'strike', 'highlight', 'verticalAlign'].some(key => Object.hasOwn(change, key))) return
  const paragraphKeys = ['alignment', 'indent', 'firstLine', 'lineHeight', 'spaceAfter', 'heading', 'listStyle']
  if (paragraphKeys.some(key => Object.hasOwn(change, key))) {
    if (!props.settings.paragraphFormatting) return
    if (element.closest('p')?.querySelector('[data-locked="true"]')) { ElMessage.warning('该段落含受保护原文，不能修改整段格式'); return }
  }
  const format = change.clear ? {} : { ...current.value.formats[selectedKey.value], ...change }
  publishChanges({ values: { ...current.value.values }, formats: { ...current.value.formats, [selectedKey.value]: format } })
  nextTick(() => syncFieldData(Boolean(change.clear)))
}
/** 同步明确指定的字符样式，未指定属性继续继承模板。 */
const applyCharacterPresentation = (element, format = {}) => {
  element.style.fontWeight = format.bold === undefined ? '' : format.bold ? 'bold' : 'normal'
  element.style.fontStyle = format.italic === undefined ? '' : format.italic ? 'italic' : 'normal'
  element.style.textDecoration = [format.underline ? 'underline' : '', format.strike ? 'line-through' : ''].filter(Boolean).join(' ')
  element.style.fontSize = format.fontSize ? `${format.fontSize}pt` : ''
  element.style.fontFamily = format.fontFamily || ''
  element.style.color = format.color ? `#${format.color.replace('#', '')}` : 'inherit'
  element.style.backgroundColor = format.highlight ? `#${format.highlight.replace('#', '')}` : ''
  element.style.verticalAlign = format.verticalAlign === 'superscript' ? 'super' : format.verticalAlign === 'subscript' ? 'sub' : ''
}
/** 将外部填写值和格式同步到已渲染字段，保留当前输入的光标位置。 */
const syncFieldData = (force = false) => {
  if (!hostRef.value) return
  hostRef.value.querySelectorAll('p').forEach(paragraph => {
    if (!originalParagraphStyles.has(paragraph)) originalParagraphStyles.set(paragraph, paragraph.getAttribute('style') || '')
    else paragraph.setAttribute('style', originalParagraphStyles.get(paragraph))
  })
  hostRef.value.querySelectorAll('[data-field-key]').forEach((element) => {
    const key = element.dataset.fieldKey
    const field = fields.value.find((item) => item.key === key)
    const value = Object.hasOwn(current.value.values, key) ? String(current.value.values[key]) : field?.value || ''
    // 同值不重建文字节点，避免每次输入后将光标移到字段开头。
    if (force || readFormattedRuns(element).map(item => item.text).join('') !== value) {
      element.replaceChildren()
      const runs = current.value.formats[key]?.runs
      if (runs?.map(item => item.text).join('') === value) { for (const run of runs) { const span = document.createElement('span'); span.textContent = run.text; applyCharacterPresentation(span, run.format); element.append(span) } }
      else element.textContent = value
    }
    const format = current.value.formats[key] || {}
    applyCharacterPresentation(element, format)
    const paragraph = element.closest('p')
    if (paragraph) {
      for (const [key, property] of [['alignment', 'textAlign'], ['lineHeight', 'lineHeight']]) if (format[key] !== undefined) paragraph.style[property] = key === 'alignment' && format[key] === 'both' ? 'justify' : format[key]
      for (const [key, property] of [['indent', 'marginLeft'], ['firstLine', 'textIndent'], ['spaceAfter', 'marginBottom']]) if (format[key] !== undefined) paragraph.style[property] = `${format[key]}pt`
      if (format.listStyle !== undefined) { paragraph.style.display = format.listStyle === 'none' ? '' : 'list-item'; paragraph.style.listStyleType = format.listStyle === 'disc' ? 'disc' : 'decimal' }
      if (format.heading !== undefined) { paragraph.style.fontWeight = Number(format.heading) ? 'bold' : ''; paragraph.style.fontSize = Number(format.heading) ? `${22 - Number(format.heading) * 2}pt` : '' }
    }
  })
  updatePreview()
}
/** 重置本次正文填写和格式，恢复模板原始内容。 */
const clearChanges = async () => {
  if (!props.settings.editing || !props.settings.resetChanges) return
  publishChanges({ values: {}, formats: {} })
  selectedKey.value = ''
  await nextTick()
  syncFieldData(true)
}
/** 将编辑区滚动比例交给预览区，关闭同步时停止传播。 */
const syncScroll = () => {
  if (props.settings.scrollSync)
    emit(
      'scroll',
      viewportRef.value.scrollTop /
        Math.max(1, viewportRef.value.scrollHeight - viewportRef.value.clientHeight)
    )
}
/** 文件变化后重新构造字段，不沿用其他模板的 DOM。 */
watch(() => props.file, renderFile)
/** 历史或权限改变时从当前正文重新记录，避免撤销改动新锁定的内容。 */
watch(() => [props.settings.history, props.settings.lockOriginal, props.settings.redTextEditing, props.regions], () => { history.reset(current.value); historyVersion.value++ }, { deep: true })
/** 开关与禁用范围变化时立即更新字段权限。 */
watch(() => [props.regions, props.settings.lockOriginal, props.settings.editing, props.settings.redTextEditing], updatePermissions, {
  deep: true,
})
/** 调用方更新填写值或格式时同步正文和预览。 */
watch(() => [props.values, props.formats], () => { current.value = { values: { ...props.values }, formats: { ...props.formats } }; syncFieldData() }, { deep: true })
/** 挂载后渲染正文并监听字段版面变化。 */
onMounted(() => {
  renderFile()
  resizeObserver = new ResizeObserver(updatePermissions)
  resizeObserver.observe(hostRef.value)
})
/** 释放布局监听并阻止未完成的渲染回写。 */
onBeforeUnmount(() => {
  renderVersion++
  resizeObserver?.disconnect()
})
</script>
<style scoped>
.editor-host {
  width: max-content;
  min-width: 100%;
}
:deep(.editor-docx-wrapper) {
  background: transparent;
  padding: 0;
}
:deep(.editor-docx-wrapper > section) {
  margin-bottom: 20px;
}
:deep(.docx-fill-field) {
  display: inline-block;
  min-width: 90px;
  min-height: 1.5em;
  border-bottom: 1px solid #73a2e9;
  background: #eff6ff;
  padding: 0 3px;
  vertical-align: baseline;
}
:deep([data-locked='true'].docx-fill-field) {
  border-bottom-color: #db5458;
  background: #fff1f2;
  cursor: not-allowed;
}
:deep([contenteditable='true']) {
  outline-offset: 2px;
}
</style>
