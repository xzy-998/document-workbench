/** 统一坐标精度，避免连续拖动产生浮点误差。 */
const formatRegionNumber = (value) => Number(Number(value || 0).toFixed(6))

/** 将区域坐标限制在对应页面内，避免拖动超出文档后无法再次选择。 */
export const normalizeRegion = (region = {}) => {
  const x = Math.min(1, Math.max(0, Number(region.x) || 0))
  const y = Math.min(1, Math.max(0, Number(region.y) || 0))
  const width = Math.min(1 - x, Math.max(0, Number(region.width) || 0))
  const height = Math.min(1 - y, Math.max(0, Number(region.height) || 0))
  return {
    ...region,
    page: Math.max(0, Math.trunc(Number(region.page) || 0)),
    x: formatRegionNumber(x),
    y: formatRegionNumber(y),
    width: formatRegionNumber(width),
    height: formatRegionNumber(height),
    disabled: region.disabled === false ? false : true,
  }
}

/** 创建带有稳定编号和默认名称的额外禁用区域。 */
export const createRegion = (region = {}, index = 0) =>
  normalizeRegion({
    id: region.id || `region-${index + 1}`,
    name: region.name || `区域 ${index + 1}`,
    content: String(region.content || '').trim(),
    source: region.source || 'draw',
    ...region,
    disabled: true,
  })

/** 将外部区域配置归一化并过滤无效的空区域。 */
export const normalizeRegions = (regions = []) =>
  (Array.isArray(regions) ? regions : [])
    .filter((region) => region.disabled !== false && Number(region.width) > 0 && Number(region.height) > 0)
    .map((region, index) => createRegion(region, index))

/** 判断页面归一化坐标是否位于权限区域内。 */
export const isPointInRegion = (region, x, y) =>
  region.disabled &&
  x >= region.x &&
  x < region.x + region.width &&
  y >= region.y &&
  y < region.y + region.height

/** 将权限区域写入 DOCX 的自定义元数据，供模板与正文编辑区继续使用。 */
export const embedRegionsInDocx = async (file, regions, fileName = '合同模板.docx') => {
  const { default: jsZip } = await import('jszip')
  const zip = await jsZip.loadAsync(await file.arrayBuffer())
  zip.file('word/contract-regions.json', JSON.stringify({ version: 1, regions: normalizeRegions(regions) }))
  const blob = await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  })
  const outputName = String(fileName).replace(/\.docx$/i, '') + '_标记版.docx'
  return new File([blob], outputName, {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  })
}

/** 从 DOCX 元数据中读取额外禁用区域，缺少元数据时返回空数组。 */
export const readRegionsFromDocx = async (file) => {
  if (!file) return []
  const { default: jsZip } = await import('jszip')
  const zip = await jsZip.loadAsync(await file.arrayBuffer())
  const metadataFile = zip.file('word/contract-regions.json')
  // 未标记的模板没有权限文件；损坏文件与无效配置交由调用方提示。
  if (!metadataFile) return []
  const metadata = JSON.parse(await metadataFile.async('string'))
  if (!Array.isArray(metadata.regions)) throw new Error('DOCX 权限配置格式错误')
  return normalizeRegions(metadata.regions)
}
