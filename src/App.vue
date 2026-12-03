<template>
  <div class="app-shell">
    <!-- 顶部标题与文件类型切换区。 -->
    <header class="app-header">
      <div class="brand">
        <span class="brand-mark">D</span>
        <div>
          <h1>文档工作台</h1>
          <p>创建、填写与管理你的文档</p>
        </div>
      </div>
      <nav class="workspace-tabs" aria-label="文件类型">
        <button
          v-for="item in workspaceOptions"
          :key="item.key"
          :class="{ active: activeWorkspace === item.key }"
          :aria-pressed="activeWorkspace === item.key"
          @click="activeWorkspace = item.key"
        >
          <span class="file-badge" :class="item.key">{{ item.label }}</span
          >{{ item.description }}
        </button>
      </nav>
      <el-button @click="panelVisible = !panelVisible"
        >{{ panelVisible ? '收起' : '展开' }}控制面板</el-button
      >
    </header>
    <div class="app-body">
      <!-- 功能配置区：按文件类型分别控制能力。 -->
      <controlPanel
        v-if="panelVisible"
        :settings="settings"
        :active-workspace="activeWorkspace"
        @change="updateSetting"
        @export-config="exportConfig"
        @import-config="importConfig"
        @reset-config="resetConfig"
      />
      <!-- 工作区：组件按需加载，并在切换时保留已导入的文件。 -->
      <main class="workspace-main">
        <section class="workspace-heading">
          <div>
            <span class="eyebrow">DOCUMENT WORKSPACE</span>
            <h2>{{ activeDescription }}工作区</h2>
          </div>
          <span class="local-badge">本地编辑 · 可选文件服务</span>
        </section>
        <KeepAlive>
          <component
            :is="activeComponent"
            :key="activeWorkspace"
            :settings="settings[activeWorkspace]"
          />
        </KeepAlive>
        <el-empty
          v-if="!settings[activeWorkspace].enabled"
          description="此工作区已关闭，可在控制面板重新开启"
        />
      </main>
    </div>
  </div>
</template>

<script setup>
import { computed, defineAsyncComponent, ref, watch, onMounted } from 'vue'
import { ElMessage } from 'element-plus'
import { createSettings, parseSettings, serializeSettings, settingsStorageKey } from './components/controlPanel/featureSettings.js'
import { downloadFile } from './shared/downloadFile.js'
import controlPanel from './components/controlPanel/controlPanel.vue'

const docxWorkspace = defineAsyncComponent(() => import('./views/docxDemo/docxDemo.vue'))
const xlsxWorkspace = defineAsyncComponent(() => import('./views/xlsxDemo/xlsxDemo.vue'))
const pdfWorkspace = defineAsyncComponent(() => import('./views/pdfDemo/pdfDemo.vue'))
// 工作区类型：docx 为 Word 文档，xlsx 为工作簿，pdf 为固定版式文件。
const workspaceOptions = [
  { key: 'docx', label: 'W', description: 'Word 文档' },
  { key: 'xlsx', label: 'X', description: 'Excel 表格' },
  { key: 'pdf', label: 'P', description: 'PDF 文档' },
]
const configError = ref('')
/** 初始化时校验本地设置，损坏配置只恢复功能默认值。 */
const loadConfiguration = () => {
  try { const saved = localStorage.getItem(settingsStorageKey); return saved ? parseSettings(saved) : createSettings() }
  catch (error) { configError.value = `设置恢复失败，已使用默认配置：${error.message}`; return createSettings() }
}
const restored = loadConfiguration()
const activeWorkspace = ref(restored.activeWorkspace)
const panelVisible = ref(restored.panelVisible)
const settings = ref(restored.settings)
/** 只保存界面与功能设置，存储不可用时保留内存中的操作结果。 */
watch([settings, activeWorkspace, panelVisible], () => {
  try { localStorage.setItem(settingsStorageKey, serializeSettings({ version: 1, settings: settings.value, activeWorkspace: activeWorkspace.value, panelVisible: panelVisible.value })) }
  catch (error) { if (!configError.value) { configError.value = error.message; ElMessage.warning('浏览器不能保存设置，本次操作仍然有效') } }
}, { deep: true })
/** 挂载后提示配置读取错误，避免初始化阶段依赖尚未挂载的界面。 */
onMounted(() => { if (configError.value) ElMessage.warning(configError.value) })
/** 下载可复用的功能配置，不包含当前文件或正文。 */
const exportConfig = () => downloadFile(new Blob([serializeSettings({ version: 1, activeWorkspace: activeWorkspace.value, panelVisible: panelVisible.value, settings: settings.value })], { type: 'application/json' }), '文档工作台功能配置.json')
/** 完整验证配置后再更新界面，错误输入不会覆盖原有设置。 */
const importConfig = async (file) => {
  try {
    if (file.size > 1024 * 1024) throw new Error('配置文件不能超过 1 MB')
    const value = parseSettings(await file.text())
    settings.value = value.settings; activeWorkspace.value = value.activeWorkspace; panelVisible.value = value.panelVisible
    ElMessage.success('功能配置已导入')
  } catch (error) { ElMessage.error(`配置导入失败：${error.message}`) }
}
/** 恢复功能默认值，不清空工作区已经导入的文件和填写内容。 */
const resetConfig = () => { settings.value = createSettings().settings; ElMessage.success('功能配置已恢复默认') }
/** 获取当前工作区的标题说明。 */
const activeDescription = computed(
  () => workspaceOptions.find((item) => item.key === activeWorkspace.value).description
)
/** 获取当前文件类型对应的按需加载组件。 */
const activeComponent = computed(
  () => ({ docx: docxWorkspace, xlsx: xlsxWorkspace, pdf: pdfWorkspace }[activeWorkspace.value])
)
/** 只更新指定工作区的功能开关。 */
const updateSetting = ({ workspace, key, value }) => {
  settings.value[workspace][key] = value
}
</script>
