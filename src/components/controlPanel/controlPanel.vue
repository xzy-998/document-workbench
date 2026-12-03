<template>
  <aside class="control-panel">
    <!-- 配置管理和检索区：只保存功能开关，不保存文档内容。 -->
    <div class="panel-title"><h2>功能控制面板</h2><p>设置自动保存，刷新后继续生效</p></div>
    <el-input v-model="search" clearable placeholder="搜索功能" aria-label="搜索功能" />
    <div class="panel-actions">
      <el-button size="small" @click="emit('export-config')">导出配置</el-button>
      <label class="config-import">导入配置<input type="file" accept=".json,application/json" aria-label="导入功能配置" @change="importConfig" /></label>
      <el-button size="small" @click="emit('reset-config')">恢复默认</el-button>
    </div>
    <div class="workspace-switch"><span>{{ activeWorkspace.toUpperCase() }} 工作区</span>
      <el-switch :model-value="settings[activeWorkspace].enabled" :aria-label="`${activeWorkspace}工作区开关`" @change="changeSetting('enabled', $event)" />
    </div>
    <!-- 功能和内容子项均由唯一清单展示；父级关闭时保留子开关状态。 -->
    <section v-for="group in currentGroups" :key="group.title" class="control-group">
      <div class="group-heading"><h3>{{ group.title }}</h3><el-button size="small" text :disabled="!settings[activeWorkspace].enabled || Boolean(group.parent && !available(group.parent))" @click="toggleGroup(group)">切换本组</el-button></div>
      <label v-for="item in group.items" :key="item.key" class="control-row">
        <span>{{ item.label }}</span><el-switch :model-value="settings[activeWorkspace][item.key]" :aria-label="item.label" :data-feature="item.key" :disabled="!settings[activeWorkspace].enabled || Boolean(item.parent && !available(item.parent))" @change="changeSetting(item.key, $event)" />
      </label>
    </section>
    <el-empty v-if="!currentGroups.length" description="没有匹配的功能" :image-size="40" />
    <p class="panel-tip">关闭入口保留当前文件和输入；保护、编辑和导出设置会同步约束实际操作。</p>
  </aside>
</template>
<script setup>
import { computed, ref } from 'vue'
import { featureGroups, isFeatureEnabled } from './featureSettings.js'
const props = defineProps({ settings: { type: Object, required: true }, activeWorkspace: { type: String, required: true } })
const emit = defineEmits(['change', 'export-config', 'import-config', 'reset-config'])
const search = ref('')
/** 按中文功能名称或字段检索，保留分组顺序。 */
const currentGroups = computed(() => featureGroups[props.activeWorkspace].map(group => ({ ...group, items: group.items.filter(item => `${group.title} ${item.label} ${item.key}`.toLowerCase().includes(search.value.trim().toLowerCase())) })).filter(group => group.items.length))
/** 读取父能力的有效状态，不修改子能力原来的设置。 */
const available = (key) => isFeatureEnabled(props.activeWorkspace, props.settings[props.activeWorkspace], key)
/** 将指定开关交由根组件统一保存。 */
const changeSetting = (key, value) => emit('change', { workspace: props.activeWorkspace, key, value })
/** 分组切换仅处理当前显示项，不改变其他组的用户设置。 */
const toggleGroup = (group) => { const value = !group.items.every(item => props.settings[props.activeWorkspace][item.key]); group.items.forEach(item => changeSetting(item.key, value)) }
/** 读取用户明确选择的配置文件，由根组件校验后整体替换。 */
const importConfig = (event) => { const file = event.target.files[0]; event.target.value = ''; if (file) emit('import-config', file) }
</script>
<style scoped>
.panel-actions { display: flex; flex-wrap: wrap; align-items: center; margin: 12px 0; }
.panel-actions > * { margin: 0 8px 8px 0; }
.config-import { display: inline-block; border: 1px solid var(--border-color); border-radius: 4px; font-size: 12px; padding: 5px 10px; cursor: pointer; }
.config-import input { display: none; }
.group-heading { display: flex; align-items: center; justify-content: space-between; }

.control-panel {
  position: sticky; top: 0; max-height: 100vh; overflow: auto;
  width: 260px;
  flex-shrink: 0;
  background: #fff;
  min-height: calc(100vh - 88px);
  border-right: 1px solid var(--border-color);
  padding: 24px 20px;
}
.panel-title h2 {
  margin: 0;
  font-size: 16px;
}
.panel-title p {
  font-size: 12px;
  color: var(--muted-color);
  margin: 8px 0 22px;
}
.workspace-switch {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 10px 12px;
  background: #edf3ff;
  border-radius: 7px;
  color: #1d4ed8;
  font-size: 13px;
  font-weight: 600;
}
.control-group {
  margin-top: 24px;
}
.control-group h3 {
  font-size: 11px;
  color: var(--muted-color);
  margin: 0 0 9px;
  letter-spacing: 1px;
}
.control-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  font-size: 13px;
  padding: 6px 0;
  min-height: 36px;
}
.panel-tip {
  padding-top: 18px;
  margin-top: 24px;
  border-top: 1px solid var(--border-color);
  color: var(--muted-color);
  font-size: 12px;
  line-height: 1.8;
}
@media (max-width: 800px) {
  .control-panel {
    position: static; max-height: 50vh;
    width: 100%;
    min-height: 0;
    border-right: 0;
    border-bottom: 1px solid var(--border-color);
    padding: 16px;
  }
  .control-group {
    margin-top: 14px;
    display: inline-block;
    vertical-align: top;
    width: 50%;
    padding-right: 20px;
  }
  .panel-tip {
    margin-top: 10px;
  }
}
</style>
