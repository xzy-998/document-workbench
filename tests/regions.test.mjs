import test from 'node:test'
import assert from 'node:assert/strict'
import { normalizeRegion, normalizeRegions, isPointInRegion } from '../src/shared/regions.js'

test('区域超界归一化，右侧和下侧边界不锁定', () => {
  const region = normalizeRegion({ x: -1, y: 0.9, width: 2, height: 2, disabled: true })
  assert.equal(region.x, 0); assert.equal(region.width, 1); assert.equal(region.height, 0.1)
  assert.equal(isPointInRegion(region, 1, 0.95), false)
  assert.equal(normalizeRegions([{ width: 0, height: 1 }]).length, 0)
})

test('区域 JSON 往返保留中文和精确格式，跨文件类型拒绝导入', async () => {
  const { serializeRegionFile, parseRegionFile } = await import('../src/shared/regionFile.js')
  const regions = [{ id: 'region-1', page: 0, x: 0.1, y: 0.2, width: 0.3, height: 0.1, disabled: true, name: '中文区域', content: '原文字段', source: 'draw' }]
  const text = serializeRegionFile('docx', regions)
  assert.deepEqual(parseRegionFile(text, 'docx', { pageCount: 1 }), regions)
  assert.throws(() => parseRegionFile(text, 'pdf', { pageCount: 1 }))
})

test('区域 JSON 拒绝重复编号、非法坐标和不存在的页码', async () => {
  const { parseRegionFile } = await import('../src/shared/regionFile.js')
  const region = { id: 'r1', page: 0, x: 0.1, y: 0.1, width: 0.2, height: 0.2, disabled: true }
  for (const regions of [[region, region], [{ ...region, x: -1 }], [{ ...region, page: 1 }]]) assert.throws(() => parseRegionFile(JSON.stringify({ version: 1, format: 'pdf', regions }), 'pdf', { pageCount: 1 }))
})
