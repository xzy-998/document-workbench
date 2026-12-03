<template>
  <section class="section-card">
    <div class="section-title">
      <div>
        <h3>区域权限标记</h3>
        <p>PDF 原有文字默认不可修改，表单填写处可额外禁用。</p>
      </div>
    </div>
    <!-- PDF 框选模式与权限列表区。 -->
    <div class="action-bar">
      <el-button :type="drawing ? 'danger' : 'default'" @click="emit('update:drawing', !drawing)">{{
        drawing ? '退出框选' : '标记不可编辑区域'
      }}</el-button
      ><el-button v-if="clearEnabled" :disabled="!regions.length" @click="emit('update:regions', [])"
        >清空区域</el-button
      ><template v-if="settings.regionTransfer"><el-button @click="exportRegions">导出区域配置</el-button><el-button @click="regionInput.click()">导入区域配置</el-button><input ref="regionInput" class="file-input" type="file" accept=".json" aria-label="导入 PDF 区域配置" @change="importRegions" /></template><span class="inline-status">共 {{ regions.length }} 个额外禁用区域</span>
    </div>
    <div v-if="showList" class="section-content">
      <el-empty v-if="!regions.length" description="原有文字无需标记" :image-size="42" />
      <div v-for="region in regions" :key="region.id" class="region-item">
        <el-input
          :model-value="region.name"
          aria-label="PDF区域名称"
          @input="renameRegion(region.id, $event)"
        />
        <p>第 {{ region.page + 1 }} 页 · 不可编辑</p>
        <el-button v-if="settings.regionLocate !== false" size="small" @click="emit('locate', region.page)">定位</el-button
        ><el-button size="small" type="danger" text @click="removeRegion(region.id)">删除</el-button>
      </div>
    </div>
  </section>
</template>
<script setup>
import { ref } from 'vue'
import { ElMessage } from 'element-plus'
import { downloadFile } from '../../../shared/downloadFile.js'
import { parseRegionFile, serializeRegionFile } from '../../../shared/regionFile.js' 
const props = defineProps({
  file: Blob,
  regions: Array,
  settings: { type: Object, default: () => ({}) },
  pageCount: Number,
  drawing: Boolean,
  showList: Boolean,
  clearEnabled: { type: Boolean, default: true },
})
const emit = defineEmits(['update:regions', 'update:drawing', 'locate'])
const regionInput = ref()
/** 导出当前 PDF 的额外禁用区域。 */
const exportRegions = () => { if (props.settings.regionTransfer) downloadFile(new Blob([serializeRegionFile('pdf', props.regions)], { type: 'application/json' }), 'PDF区域配置.json') }
/** JSON 校验全部通过后才整体替换 PDF 权限配置。 */
const importRegions = async (event) => {
  const source = props.file
  const file = event.target.files[0]; event.target.value = ''
  if (!file || !props.settings.regionTransfer) return
  try { if (file.size > 1024 * 1024) throw new Error('区域配置不能超过 1 MB'); const regions = parseRegionFile(await file.text(), 'pdf', { pageCount: props.pageCount }); if (source === props.file && props.settings.regionTransfer) emit('update:regions', regions) }
  catch (error) { ElMessage.error(`区域导入失败：${error.message}`) }
}
/** 更新当前禁用区域的可读名称。 */
const renameRegion = (id, name) =>
  emit(
    'update:regions',
    props.regions.map((region) => (region.id === id ? { ...region, name } : region))
  )
/** 删除已选的 PDF 额外禁用区域。 */
const removeRegion = (id) =>
  emit(
    'update:regions',
    props.regions.filter((region) => region.id !== id)
  )
</script>
