/** 校验约定的区域 JSON，跨文件类型、无效坐标与重复编号都明确拒绝。 */
export const parseRegionFile = (text, format, { pageCount = Infinity, sheetNames = [] } = {}) => {
  const data = JSON.parse(text)
  if (!data || data.version !== 1 || data.format !== format || !Array.isArray(data.regions) || data.regions.length > 10000) throw new Error('区域配置版本、文件类型或数量不正确')
  if (Object.keys(data).some(key => !['version', 'format', 'regions'].includes(key))) throw new Error('区域配置包含未知字段')
  const ids = new Set()
  for (const region of data.regions) {
    if (!region || typeof region !== 'object' || typeof region.id !== 'string' || !region.id || ids.has(region.id)) throw new Error('区域编号缺失或重复')
    ids.add(region.id)
    if (format === 'xlsx') {
      if (typeof region.sheetName !== 'string' || (sheetNames.length && !sheetNames.includes(region.sheetName))) throw new Error('区域工作表不存在')
      const range = region.range
      if (!range?.s || !range?.e || ![range.s.r, range.s.c, range.e.r, range.e.c].every(Number.isInteger) || range.s.r < 0 || range.s.c < 0 || range.e.r < range.s.r || range.e.c < range.s.c || range.e.r >= 1048576 || range.e.c >= 16384) throw new Error('单元格区域坐标不正确')
    } else {
      if (!Number.isInteger(region.page) || region.page < 0 || region.page >= pageCount || !['x', 'y', 'width', 'height'].every(key => Number.isFinite(region[key])) || region.x < 0 || region.y < 0 || region.width <= 0 || region.height <= 0 || region.x + region.width > 1.000001 || region.y + region.height > 1.000001 || region.disabled !== true) throw new Error('区域页码、坐标或权限不正确')
    }
    for (const key of ['name', 'content', 'source', 'start', 'end', 'prop', 'value', 'role', 'signType', 'sealType']) if (region[key] !== undefined && typeof region[key] !== 'string') throw new Error('区域文字字段类型不正确')
  }
  return data.regions
}

/** 按版本和文件类型导出区域，使用同一校验确保导出文件可回读。 */
export const serializeRegionFile = (format, regions) => {
  const text = JSON.stringify({ version: 1, format, regions }, null, 2)
  parseRegionFile(text, format)
  return text
}
