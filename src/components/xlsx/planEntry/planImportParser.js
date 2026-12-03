// 采招计划导入解析：纯前端解析模板同格式 XLSX，含表头定位、按列类型解析与内嵌附件提取。
// 移植自采招平台 planImportParser.mjs，jszip 改为按需加载并支持关闭内嵌附件解析。

import { planImportColumnDefs } from './planImportTemplate.js'

// 单次导入最多 1000 条计划，与服务端历史限制一致。
const planImportMaxRows = 1000

// 解码 XML 实体，包括命名实体和十进制、十六进制数字实体。
function decodeXmlEntities(text) {
  return String(text).replace(/&(?:#x([0-9a-fA-F]+);|#(\d+);|amp;|lt;|gt;|quot;|apos;)/g, (match, hex, decimal) => {
    if (hex) return String.fromCodePoint(parseInt(hex, 16))
    if (decimal) return String.fromCodePoint(Number(decimal))
    return { '&amp;': '&', '&lt;': '<', '&gt;': '>', '&quot;': '"', '&apos;': "'" }[match] ?? match
  })
}

// 解析单元格或 xf 节点的属性为对象。
function parseXmlAttributes(fragment) {
  const attributes = {}
  for (const match of String(fragment).matchAll(/([A-Za-z_][\w:-]*)="([^"]*)"/g)) {
    attributes[match[1]] = decodeXmlEntities(match[2])
  }
  return attributes
}

// Excel 内置日期格式编号。
const builtinDateFormatIds = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58])

// 判断自定义格式编码是否表示日期或时间。
function isDateFormatCode(code) {
  if (!code || code.toLowerCase() === 'general') return false
  const normalized = code.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '')
  return /[ymdhs]/i.test(normalized)
}

// 读取样式表，返回按 xf 索引存放的日期格式标记。
function parseDateStyleIndexes(stylesXml) {
  const dateStyleIndexes = new Set()
  if (!stylesXml) return dateStyleIndexes
  const customFormats = new Map()
  for (const match of stylesXml.matchAll(/<numFmt\b([^>]*?)(?:\/>|>)/g)) {
    const attributes = parseXmlAttributes(match[1])
    if (attributes.numFmtId !== undefined) customFormats.set(String(attributes.numFmtId), attributes.formatCode || '')
  }
  const cellXfsMatch = /<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml)
  if (!cellXfsMatch) return dateStyleIndexes
  let xfIndex = 0
  for (const match of cellXfsMatch[1].matchAll(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)) {
    const attributes = parseXmlAttributes(match[0])
    const numFmtId = attributes.numFmtId === undefined ? '0' : String(attributes.numFmtId)
    const customCode = customFormats.get(numFmtId)
    if (customCode !== undefined ? isDateFormatCode(customCode) : builtinDateFormatIds.has(Number(numFmtId))) {
      dateStyleIndexes.add(xfIndex)
    }
    xfIndex += 1
  }
  return dateStyleIndexes
}

// 读取共享字符串表，富文本段落拼接为完整文本。
function parseSharedStrings(sharedStringsXml) {
  const strings = []
  if (!sharedStringsXml) return strings
  for (const match of sharedStringsXml.matchAll(/<si>([\s\S]*?)<\/si>/g)) {
    strings.push([...match[1].matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(item => decodeXmlEntities(item[1])).join(''))
  }
  return strings
}

// 将 Excel 日期序列号转换为 YYYY-MM-DD 文本。
function formatExcelSerialDate(serial) {
  const date = new Date(Math.round((Number(serial) - 25569) * 86400000))
  if (Number.isNaN(date.getTime())) return ''
  const year = date.getUTCFullYear()
  const month = String(date.getUTCMonth() + 1).padStart(2, '0')
  const day = String(date.getUTCDate()).padStart(2, '0')
  return `${year}-${month}-${day}`
}

// 读取单元格显示文本，日期格式的数值转换为日期文本。
function readCellDisplayText(cellAttributes, cellBody, sharedStrings, dateStyleIndexes) {
  const type = cellAttributes.t
  const valueMatch = /<v>([\s\S]*?)<\/v>/.exec(cellBody || '')
  const rawValue = valueMatch ? decodeXmlEntities(valueMatch[1]) : ''
  if (type === 'inlineStr') {
    return [...(cellBody || '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(item => decodeXmlEntities(item[1])).join('')
  }
  if (type === 's') {
    return sharedStrings[Number(rawValue)] ?? ''
  }
  if (type === 'b') {
    return rawValue === '1' ? '是' : '否'
  }
  if (type === 'str' || type === 'e') {
    return rawValue
  }
  if (rawValue === '') return { text: '', isDateNumber: false }
  if (dateStyleIndexes.has(Number(cellAttributes.s))) {
    return { text: formatExcelSerialDate(rawValue), isDateNumber: true }
  }
  return { text: rawValue, isDateNumber: false }
}

// 将工作表 XML 解析为按行号组织的单元格文本网格。
function parseSheetGrid(sheetXml, sharedStrings, dateStyleIndexes) {
  const grid = new Map()
  for (const rowMatch of sheetXml.matchAll(/<row\b[^>]*?\br="(\d+)"[^>]*?>([\s\S]*?)<\/row>/g)) {
    const rowNumber = Number(rowMatch[1])
    const rowCells = new Map()
    for (const cellMatch of rowMatch[2].matchAll(/<c\s([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const attributes = parseXmlAttributes(cellMatch[1])
      const reference = /^([A-Z]+)\d+$/.exec(attributes.r || '')
      if (!reference) continue
      const display = readCellDisplayText(attributes, cellMatch[2], sharedStrings, dateStyleIndexes)
      const cell = typeof display === 'string' ? { text: display, isDateNumber: false } : display
      if (cell.text !== '') rowCells.set(reference[1], cell)
    }
    if (rowCells.size) grid.set(rowNumber, rowCells)
  }
  return grid
}

// 读取工作簿中第一个非隐藏工作表的内容与包内路径。
async function readPrimarySheet(zip) {
  const workbookXml = await zip.file('xl/workbook.xml')?.async('string')
  if (!workbookXml) throw new Error('无法读取工作簿结构')
  const relationshipsXml = await zip.file('xl/_rels/workbook.xml.rels')?.async('string') || ''
  const relationships = new Map()
  for (const match of relationshipsXml.matchAll(/<Relationship\b([^>]*?)(?:\/>|>)/g)) {
    const attributes = parseXmlAttributes(match[1])
    if (attributes.Id) relationships.set(attributes.Id, attributes.Target || '')
  }
  for (const match of workbookXml.matchAll(/<sheet\b([^>]*?)(?:\/>|>)/g)) {
    const attributes = parseXmlAttributes(match[1])
    if (attributes.state === 'hidden' || attributes.state === 'veryHidden') continue
    const target = relationships.get(attributes['r:id'] || '')
    if (!target) continue
    const normalizedTarget = target.replace(/^\/?xl\//, '').replace(/^\//, '')
    const sheetPath = `xl/${normalizedTarget}`
    const sheetXml = await zip.file(sheetPath)?.async('string') || await zip.file(`xl/${target}`)?.async('string')
    if (sheetXml) return { sheetXml, sheetPath }
  }
  throw new Error('未找到可导入的工作表')
}

const cfbEndOfChain = 0xFFFFFFFE
const cfbFreeSector = 0xFFFFFFFF

// 按链表读取 CFB 扇区并拼接为字节数组。
function readCfbChain(view, fat, startSector, sectorSize) {
  const chunks = []
  let sector = startSector
  const visited = new Set()
  while (sector !== cfbEndOfChain && sector !== cfbFreeSector && sector * sectorSize + sectorSize <= view.byteLength) {
    if (visited.has(sector)) break
    visited.add(sector)
    const offset = sectorSize + sector * sectorSize
    chunks.push(new Uint8Array(view.buffer, view.byteOffset + offset, sectorSize))
    sector = fat[sector] ?? cfbEndOfChain
  }
  const total = chunks.reduce((sum, chunk) => sum + chunk.length, 0)
  const bytes = new Uint8Array(total)
  let offset = 0
  chunks.forEach(chunk => { bytes.set(chunk, offset); offset += chunk.length })
  return bytes
}

// 解析 OLE 复合文档的 FAT 与目录，返回根目录、目录项与读取流的函数。
function parseCfbDocument(buffer) {
  const view = new DataView(buffer)
  if (view.byteLength < 512) return null
  for (let index = 0; index < 8; index += 1) {
    if (view.getUint8(index) !== [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1][index]) return null
  }
  const sectorSize = 1 << view.getUint16(0x1E, true)
  const firstDirSector = view.getUint32(0x30, true)
  const miniStreamCutoff = view.getUint32(0x38, true)
  const fatSectorNumbers = []
  for (let index = 0; index < 109; index += 1) {
    const sector = view.getUint32(0x4C + index * 4, true)
    if (sector !== cfbFreeSector) fatSectorNumbers.push(sector)
  }
  const fat = new Array(Math.ceil(view.byteLength / sectorSize)).fill(cfbFreeSector)
  // DIFAT 按顺序列出 FAT 扇区位置，第 N 个 FAT 扇区负责第 N 组扇区号的映射。
  fatSectorNumbers.forEach((fatSector, ordinal) => {
    const entries = sectorSize / 4
    for (let index = 0; index < entries; index += 1) {
      fat[ordinal * entries + index] = view.getUint32(sectorSize + fatSector * sectorSize + index * 4, true)
    }
  })
  const directoryBytes = readCfbChain(view, fat, firstDirSector, sectorSize)
  const entries = []
  for (let offset = 0; offset + 128 <= directoryBytes.length; offset += 128) {
    const nameLength = new DataView(directoryBytes.buffer, directoryBytes.byteOffset + offset + 64, 2).getUint16(0, true)
    const name = nameLength > 0 ? new TextDecoder('utf-16le').decode(new Uint8Array(directoryBytes.buffer, directoryBytes.byteOffset + offset, Math.max(0, nameLength - 2))) : ''
    const entryView = new DataView(directoryBytes.buffer, directoryBytes.byteOffset + offset, 128)
    entries.push({
      name,
      type: entryView.getUint8(66),
      child: entryView.getUint32(76, true),
      left: entryView.getUint32(68, true),
      right: entryView.getUint32(72, true),
      startSector: entryView.getUint32(116, true),
      size: entryView.getUint32(120, true),
    })
  }
  const root = entries.find(entry => entry.type === 5)
  if (!root) return null
  const miniStream = root.size ? readCfbChain(view, fat, root.startSector, sectorSize) : new Uint8Array(0)
  const miniSectorSize = 64
  const readStream = entry => {
    if (!entry.size) return new Uint8Array(0)
    if (entry.size >= miniStreamCutoff) return readCfbChain(view, fat, entry.startSector, sectorSize).slice(0, entry.size)
    const chunks = []
    let sector = entry.startSector
    let remaining = entry.size
    const visited = new Set()
    while (sector !== cfbEndOfChain && sector !== cfbFreeSector && remaining > 0 && !visited.has(sector)) {
      visited.add(sector)
      const offset = sector * miniSectorSize
      const length = Math.min(miniSectorSize, remaining, Math.max(0, miniStream.length - offset))
      chunks.push(miniStream.slice(offset, offset + length))
      remaining -= length
      sector = fat[sector] ?? cfbEndOfChain
    }
    const bytes = new Uint8Array(entry.size)
    let position = 0
    chunks.forEach(chunk => { bytes.set(chunk, position); position += chunk.length })
    return bytes
  }
  return { entries, readStream }
}

// 从 Ole10Native 流还原嵌入文件的名称和内容。
// 布局：DWORD totalSize + WORD flags + ASCIZ 标签 + ASCIZ 路径 + 4 字节保留 +
// ASCIZ 临时路径 + DWORD 数据长度 + 数据。
function extractOle10Native(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  if (bytes.byteLength < 20) return null
  // totalSize 应不超过流自身长度；不满足说明不是 Ole10Native 布局(如误把原始文件流当 Ole10Native)。
  if (view.getUint32(0, true) > bytes.byteLength) return null
  let offset = 4 + 2
  const readAnsiString = start => {
    let end = start
    while (end < bytes.byteLength && bytes[end] !== 0) end += 1
    return { text: new TextDecoder('gbk').decode(bytes.subarray(start, end)), end: end + 1 }
  }
  const label = readAnsiString(offset)
  offset = label.end
  const path = readAnsiString(offset)
  offset = path.end
  offset += 4 // 保留字段
  // 临时路径长度字段（DWORD）后跟临时路径字符串，长度不含结尾 NUL 时补跳一字节。
  const tempPathLength = view.getUint32(offset, true)
  offset += 4
  if (!Number.isFinite(tempPathLength) || tempPathLength < 0 || offset + tempPathLength > bytes.byteLength) return null
  offset += tempPathLength
  if (bytes[offset] === 0) offset += 1
  if (offset + 4 > bytes.byteLength) return null
  const dataSize = view.getUint32(offset, true)
  offset += 4
  if (dataSize === 0 || offset + dataSize > bytes.byteLength) return null
  const name = (label.text || path.text.split(/[\\/]/).pop() || '附件').trim()
  return { name, data: bytes.subarray(offset, offset + dataSize) }
}

// Office 内嵌对象的 progId 到附件扩展名映射。
const progIdExtensionMap = new Map([
  ['Excel.Sheet.12', '.xlsx'],
  ['Excel.SheetMacroEnabled.12', '.xlsm'],
  ['Excel.Sheet.8', '.xls'],
  ['Word.Document.12', '.docx'],
  ['Word.Document.8', '.doc'],
  ['PowerPoint.Show.12', '.pptx'],
  ['PowerPoint.Show.8', '.ppt'],
])

// 读取 OLE 嵌入对象 bin 的原始文件，识别 Ole10Native 与原生 package 流。
function extractEmbeddedFileFromOle(buffer, progId = '') {
  const document = parseCfbDocument(buffer)
  if (!document) return null
  // 系统导出文件会把真实附件名（可能含中文）写入 \u0001FileName 流（UTF-16LE），优先采用。
  const fileNameEntry = document.entries.find(entry => entry.name === '\u0001FileName')
  const customName = fileNameEntry
    ? new TextDecoder('utf-16le').decode(document.readStream(fileNameEntry)).replace(/\0/g, '').trim()
    : ''
  let extracted = null
  const nativeEntry = document.entries.find(entry => entry.name === '\u0001Ole10Native' || entry.name === 'Ole10Native')
  if (nativeEntry) {
    extracted = extractOle10Native(document.readStream(nativeEntry))
    if (extracted) extracted = { ...extracted, named: true }
  }
  if (!extracted) {
    const packageEntry = document.entries.find(entry => entry.type === 2 && /^(?:package|contents)$/i.test(entry.name))
    if (packageEntry) {
      const stream = document.readStream(packageEntry)
      extracted = extractOle10Native(stream)
      if (extracted) extracted = { ...extracted, named: true }
      // Office 2007+ 以原生 OOXML 包写入 package/Contents 流，内容即原始文件；原始文件名未保存，按 progId 合成。
      else if (stream.length) extracted = { name: `附件${progIdExtensionMap.get(progId) ?? '.bin'}`, data: stream, named: false }
    }
  }
  if (extracted && customName) extracted = { ...extracted, name: sanitizeEmbeddedFileName(customName) || extracted.name, named: true }
  return extracted
}

// 判断字节流是否为 OLE 复合文档（CFB）。
function isCfbBytes(bytes) {
  const signature = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]
  return bytes.length >= 8 && signature.every((byte, index) => bytes[index] === byte)
}

// package 关系内嵌的 Office 文档（如 Excel.Sheet.12 的 .xlsx）不携带原始文件名，按部件扩展名合成附件名。
function buildEmbeddedPackageName(target) {
  const extension = /\.([A-Za-z0-9]{1,8})$/.exec(target)?.[0] ?? ''
  return `附件${extension}`
}

// 读取 EMF 图标里的文本记录（EMR_EXTTEXTOUTW/A）。“显示为图标”的内嵌对象会把原始文件名渲染进图标。
function extractEmfText(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const pieces = []
  let offset = 0
  while (offset + 8 <= bytes.byteLength) {
    const type = view.getUint32(offset, true)
    const size = view.getUint32(offset + 4, true)
    if (size < 8 || offset + size > bytes.byteLength) break
    if (type === 83 || type === 84) {
      const charCount = view.getUint32(offset + 44, true)
      const textOffset = view.getUint32(offset + 48, true)
      const charSize = type === 84 ? 2 : 1
      if (charCount > 0 && charCount <= 1024 && textOffset >= 76 && textOffset + charCount * charSize <= size) {
        const raw = bytes.subarray(offset + textOffset, offset + textOffset + charCount * charSize)
        pieces.push(new TextDecoder(type === 84 ? 'utf-16le' : 'gbk').decode(raw))
      }
    }
    offset += size
  }
  return pieces.join('').trim()
}

// 校验 EMF 提取的文件名：须为带扩展名的单行名称，避免把图标上的其他文字误当文件名。
function sanitizeEmbeddedFileName(text) {
  const base = String(text || '').replace(/[\r\n]+/g, '').trim().split(/[\\/]/).pop().trim()
  if (!base || base.length > 255 || /[\u0000-\u001f]/.test(base)) return ''
  return /\.[A-Za-z0-9]{1,8}$/.test(base) ? base : ''
}

// 读取数据表内嵌 OLE 对象，按锚定行范围返回原始附件文件。
async function readSheetEmbeddedFiles(zip, sheetXml, sheetPath, reportIssue = () => {}) {
  const embeddedGroups = []
  const sheetName = sheetPath.split('/').pop()
  const relsPath = `xl/worksheets/_rels/${sheetName}.rels`
  const relsXml = await zip.file(relsPath)?.async('string') || ''
  const relationships = []
  for (const match of relsXml.matchAll(/<Relationship\b([^>]*?)(?:\/>|>)/g)) {
    relationships.push(parseXmlAttributes(match[1]))
  }
  const normalizeTarget = target => target.replace(/^\.\.\//, 'xl/').replace(/^\//, '')
  const oleTargets = new Map()
  for (const match of sheetXml.matchAll(/<oleObject\b([^>]*?)(?:\/>|>[\s\S]*?<\/oleObject>)/g)) {
    const attributes = parseXmlAttributes(match[1])
    const relationship = relationships.find(item => item.Id === attributes['r:id'])
    if (relationship?.Target) oleTargets.set(String(attributes.shapeId ?? ''), { target: normalizeTarget(relationship.Target), progId: attributes.progId || '' })
  }
  if (!oleTargets.size) return embeddedGroups
  // VML 锚点按形状编号定位对象的行范围，并记录图标图片关系（图标 EMF 文本携带原始文件名）。
  const anchorsByShapeId = new Map()
  for (const relationship of relationships.filter(item => (item.Type || '').endsWith('/vmlDrawing'))) {
    const vmlPath = normalizeTarget(relationship.Target)
    const vmlXml = await zip.file(vmlPath)?.async('string') || ''
    const vmlDirectory = vmlPath.split('/').slice(0, -1).join('/')
    const vmlRelsXml = await zip.file(`${vmlDirectory}/_rels/${vmlPath.split('/').pop()}.rels`)?.async('string') || ''
    const vmlImageTargets = new Map()
    for (const match of vmlRelsXml.matchAll(/<Relationship\b([^>]*?)(?:\/>|>)/g)) {
      const attributes = parseXmlAttributes(match[1])
      if ((attributes.Type || '').endsWith('/image') && attributes.Id) vmlImageTargets.set(attributes.Id, normalizeTarget(attributes.Target))
    }
    for (const match of vmlXml.matchAll(/<v:shape\b[^>]*id="([^"]*)"[^>]*>([\s\S]*?)<\/v:shape>/g)) {
      const shapeId = /_x0000_s(\d+)$/.exec(match[1])?.[1] ?? match[1]
      const anchor = /<x:Anchor>([^<]+)<\/x:Anchor>/.exec(match[2])
      if (!anchor) continue
      const parts = anchor[1].split(',').map(Number)
      if (parts.length < 8 || !Number.isFinite(parts[2]) || !Number.isFinite(parts[6])) continue
      const imageRelId = /<v:imagedata\b[^>]*o:relid="([^"]*)"/.exec(match[2])?.[1] || ''
      anchorsByShapeId.set(shapeId, { topRow: parts[2] + 1, bottomRow: parts[6] + 1, topOffset: parts[3], bottomOffset: parts[7], imageTarget: vmlImageTargets.get(imageRelId) || '' })
    }
  }
  // 部分表格软件仅写 DrawingML 锚点；对 VML 缺失的形状从 drawing1.xml 补齐行范围（行偏移为 EMU）。
  const drawingRelationship = relationships.find(item => (item.Type || '').endsWith('/drawing'))
  if (drawingRelationship) {
    const drawingPath = normalizeTarget(drawingRelationship.Target)
    const drawingXml = await zip.file(drawingPath)?.async('string') || ''
    const drawingDirectory = drawingPath.split('/').slice(0, -1).join('/')
    const drawingRelsXml = await zip.file(`${drawingDirectory}/_rels/${drawingPath.split('/').pop()}.rels`)?.async('string') || ''
    const drawingImageTargets = new Map()
    for (const match of drawingRelsXml.matchAll(/<Relationship\b([^>]*?)(?:\/>|>)/g)) {
      const attributes = parseXmlAttributes(match[1])
      if ((attributes.Type || '').endsWith('/image') && attributes.Id) drawingImageTargets.set(attributes.Id, normalizeTarget(attributes.Target))
    }
    for (const match of drawingXml.matchAll(/<xdr:(?:two|one)CellAnchor\b[\s\S]*?<\/xdr:\w+CellAnchor>/g)) {
      const shapeId = /<xdr:cNvPr\b[^>]*\bid="(\d+)"/.exec(match[0])?.[1]
      if (!shapeId || anchorsByShapeId.has(shapeId)) continue
      const fromRow = Number(/<xdr:from>[\s\S]*?<xdr:row>(\d+)<\/xdr:row>/.exec(match[0])?.[1])
      if (!Number.isFinite(fromRow)) continue
      const toRow = Number(/<xdr:to>[\s\S]*?<xdr:row>(\d+)<\/xdr:row>/.exec(match[0])?.[1])
      const fromOffsetPx = Math.round(Number(/<xdr:from>[\s\S]*?<xdr:rowOff>(-?\d+)<\/xdr:rowOff>/.exec(match[0])?.[1] ?? 0) / 9525)
      const toOffsetPx = Number.isFinite(toRow) ? Math.round(Number(/<xdr:to>[\s\S]*?<xdr:rowOff>(-?\d+)<\/xdr:rowOff>/.exec(match[0])?.[1] ?? 0) / 9525) : fromOffsetPx
      const imageRelId = /<a:blip\b[^>]*r:embed="([^"]*)"/.exec(match[0])?.[1] || ''
      anchorsByShapeId.set(shapeId, { topRow: fromRow + 1, bottomRow: (Number.isFinite(toRow) ? toRow : fromRow) + 1, topOffset: fromOffsetPx, bottomOffset: toOffsetPx, imageTarget: drawingImageTargets.get(imageRelId) || '' })
    }
  }
  // 行高用于把锚点偏移换算为绝对位置；图标跨多行时绑定覆盖像素最多的数据行。
  const defaultRowHeight = Number(parseXmlAttributes(/<sheetFormatPr\b([^>]*?)(?:\/>|>)/.exec(sheetXml)?.[1] || '').defaultRowHeight) || 14
  const rowHeights = new Map()
  for (const match of sheetXml.matchAll(/<row\b([^>]*?)(?:\/>|>)/g)) {
    const attributes = parseXmlAttributes(match[1])
    const rowNumber = Number(attributes.r)
    const height = Number(attributes.ht)
    if (Number.isFinite(rowNumber) && rowNumber >= 1) rowHeights.set(rowNumber, Number.isFinite(height) && height > 0 ? height : defaultRowHeight)
  }
  const pointToPixel = 4 / 3
  const maxAnchorRow = Math.max(1, ...[...anchorsByShapeId.values()].map(anchor => anchor.bottomRow))
  const rowTopPixels = new Map([[1, 0]])
  let heightCursor = 0
  for (let row = 1; row <= maxAnchorRow; row += 1) {
    heightCursor += (rowHeights.get(row) ?? defaultRowHeight) * pointToPixel
    rowTopPixels.set(row + 1, heightCursor)
  }
  const pickPrimaryRow = anchor => {
    const top = (rowTopPixels.get(anchor.topRow) ?? 0) + anchor.topOffset
    const bottom = (rowTopPixels.get(anchor.bottomRow) ?? top) + anchor.bottomOffset
    let bestRow = anchor.topRow
    let bestOverlap = -Infinity
    for (let row = anchor.topRow; row <= anchor.bottomRow; row += 1) {
      const rowTop = rowTopPixels.get(row) ?? 0
      const rowBottom = rowTopPixels.get(row + 1) ?? rowTop + defaultRowHeight * pointToPixel
      const overlap = Math.min(bottom, rowBottom) - Math.max(top, rowTop)
      if (overlap > bestOverlap) {
        bestOverlap = overlap
        bestRow = row
      }
    }
    return bestRow
  }
  for (const [shapeId, embedded] of oleTargets) {
    const anchor = anchorsByShapeId.get(shapeId)
    if (!anchor) {
      reportIssue(0, '内嵌对象缺少锚点位置，未导入')
      continue
    }
    const bytes = await zip.file(embedded.target)?.async('uint8array')
    if (!bytes) {
      reportIssue(anchor.topRow, '内嵌对象文件缺失，未导入')
      continue
    }
    let extracted = null
    try {
      extracted = extractEmbeddedFileFromOle(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength), embedded.progId)
    } catch (error) {
      extracted = null
    }
    // Excel/WPS 以“由文件创建”内嵌 Office 文档时存为 package 关系（原生 OOXML 包而非 CFB），部件内容本身就是附件。
    if (!extracted && !isCfbBytes(bytes)) {
      extracted = { name: buildEmbeddedPackageName(embedded.target), data: bytes, named: false }
    }
    if (!extracted) {
      reportIssue(anchor.topRow, '该行内嵌对象不是可识别的附件格式，未导入')
      continue
    }
    // Ole10Native 之外的形态不含原始文件名；WPS/Excel 会把文件名渲染进图标 EMF 文本，优先取它。
    if (!extracted.named && anchor.imageTarget) {
      const imageBytes = await zip.file(anchor.imageTarget)?.async('uint8array')
      const iconName = imageBytes ? sanitizeEmbeddedFileName(extractEmfText(imageBytes)) : ''
      if (iconName) extracted = { ...extracted, name: iconName }
    }
    embeddedGroups.push({ ...anchor, primaryRow: pickPrimaryRow(anchor), files: [{ name: extracted.name, bytes: extracted.data }] })
  }
  return embeddedGroups
}

// 将内嵌附件按锚定行范围绑定到导入行：优先覆盖面积最大的行，其次范围内其他行，
// 再次范围后最近的行，最后范围前最近的行；锚定在已填写内容但被跳过的行上时不挪绑。
function bindEmbeddedFilesToRows(records, embeddedGroups, reportIssue, droppedContentRowNumbers = new Set()) {
  embeddedGroups.forEach(group => {
    if (droppedContentRowNumbers.has(group.primaryRow)) {
      reportIssue(group.primaryRow, '附件', group.files.map(file => file.name).join('、'), '该行计划未导入，行内附件未导入')
      return
    }
    const candidates = records.filter(record => record.rowNumber >= group.topRow && record.rowNumber <= group.bottomRow)
    let target = candidates.find(record => record.rowNumber === group.primaryRow)
      || candidates[0]
      || records.find(record => record.rowNumber > group.bottomRow)
      || [...records].reverse().find(record => record.rowNumber < group.topRow)
    if (!target) {
      reportIssue(group.topRow, '附件', group.files.map(file => file.name).join('、'), '附件对象未对应任何计划明细行，未导入')
      return
    }
    group.files.forEach(file => {
      target.attachmentFiles.push(file)
      // 内嵌附件覆盖同行的文件名记录，以真实文件为准。
      target.attachmentNames = []
    })
  })
}

// 规范表头文本：去首尾空白并移除内部空格（含全角）。
function normalizeHeaderText(text) {
  return String(text || '').replace(/[\s　]/g, '')
}

// 建立表头到列定义的映射，仅识别当前模板表头。
function buildHeaderDefinitionMap() {
  const headerMap = new Map()
  planImportColumnDefs.forEach(definition => {
    const normalized = normalizeHeaderText(definition.header)
    if (normalized && !headerMap.has(normalized)) headerMap.set(normalized, definition)
  })
  return headerMap
}

// 在前 10 行内定位表头行，要求新模板的全部表头齐备，缺列时给出具体提示。
function locateHeaderRow(grid, headerMap) {
  const rowNumbers = [...grid.keys()].sort((a, b) => a - b).slice(0, 10)
  let best = null
  for (const rowNumber of rowNumbers) {
    const columns = new Map()
    grid.get(rowNumber).forEach((cell, columnLetter) => {
      const definition = headerMap.get(normalizeHeaderText(cell.text))
      if (definition && !columns.has(definition.header)) columns.set(columnLetter, definition)
    })
    if (!best || columns.size > best.columns.size) best = { rowNumber, columns }
  }
  if (!best) throw new Error('Excel 表头不符合采购计划录入模板')
  const matchedHeaders = new Set([...best.columns.values()].map(definition => definition.header))
  const missingHeaders = planImportColumnDefs.map(definition => definition.header).filter(header => !matchedHeaders.has(header))
  if (missingHeaders.length) {
    throw new Error(`Excel 表头不符合采购计划录入模板，缺少列：${missingHeaders.join('、')}`)
  }
  return best
}

// 按分隔符拆分多值单元格文本。
function splitMultiValueText(text) {
  return String(text || '').split(/[、；;，,]/).map(item => item.trim()).filter(Boolean)
}

// 按标签或值匹配选项，返回选项真实值。
function matchOptionValue(options, input) {
  const trimmed = String(input ?? '').trim()
  if (trimmed === '') return { matched: false }
  for (const option of options || []) {
    if (option === null || option === undefined) continue
    if (typeof option !== 'object') {
      if (String(option) === trimmed) return { matched: true, value: option }
      continue
    }
    const value = option.value ?? option.orgCode
    if (value !== undefined && String(value) === trimmed) return { matched: true, value }
    const label = option.label ?? option.orgName ?? option.orgText
    if (label !== undefined && String(label) === trimmed) return { matched: true, value }
  }
  return { matched: false }
}

// 匹配经办部门，编码、完整名称或部门名均可，返回组织信息。
function matchDepartment(departments, input) {
  const trimmed = String(input ?? '').trim()
  if (trimmed === '') return null
  return (departments || []).find(item => [item.orgCode, item.orgName, item.orgText].some(field => field !== undefined && field !== null && String(field) === trimmed)) || null
}

// 在业务类型树的指定深度按中文名或编码查找节点，返回根到节点的完整路径。
// 名称在同级出现多次时全部返回，交由上层去重。
function findCategoryPathsByLevel(businessTypes, rootValue, name, depth) {
  const root = (businessTypes || []).find(item => String(item?.value) === String(rootValue))
  if (!root) return []
  const paths = []
  const walk = (node, currentPath) => {
    if (currentPath.length === depth) {
      if (String(node?.label) === String(name) || String(node?.value) === String(name)) paths.push([...currentPath])
      return
    }
    (node?.children || []).forEach(child => walk(child, [...currentPath, child.value]))
  }
  ;(root.children || []).forEach(child => walk(child, [root.value, child.value]))
  return paths
}

// 校验并规范化年月或日期文本为 YYYY-MM-DD。
function normalizeMonthValue(text) {
  const matched = /^(\d{4})[-/.年](\d{1,2})(?:[-/.月](\d{1,2})日?)?$/.exec(String(text || '').trim())
  if (!matched) return ''
  const year = Number(matched[1])
  const month = Number(matched[2])
  const day = matched[3] ? Number(matched[3]) : 1
  const isLeapYear = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0)
  const monthDays = [31, isLeapYear ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
  if (month < 1 || month > 12 || day < 1 || day > monthDays[month - 1]) return ''
  return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`
}

// 校验并规范化金额文本，返回数值或空字符串。
function normalizeAmountValue(text, reportIssue) {
  const cleaned = String(text ?? '').replace(/[,\s，]/g, '')
  if (cleaned === '') return ''
  if (!/^\d+(\.\d+)?$/.test(cleaned)) {
    reportIssue('金额格式不正确，应为非负数字')
    return ''
  }
  if (!/^\d{1,16}(\.\d{1,2})?$/.test(cleaned)) {
    reportIssue(cleaned.includes('.') && cleaned.split('.')[1].length > 2 ? '金额最多保留两位小数' : '金额整数部分不超过 16 位')
    return Number(cleaned)
  }
  return Number(cleaned)
}

/*
 * 纯前端解析采购计划导入文件。
 * file 支持 Blob/File/ArrayBuffer；config 与模板生成一致：
 * { lists, departments, businessTypes, lineDepartments, businessCategoryReference }
 * options.embedded 为 false 时跳过内嵌附件提取，只解析单元格文本。
 * 返回 { rows: [{ rowNumber, data, attachmentNames, attachmentFiles }], issues: [{ row, header, value, message }] }
 */
export async function parsePlanImportFile(file, config = {}, options = {}) {
  const lists = config.lists || {}
  const departments = config.departments || []
  const businessTypes = config.businessTypes || []
  const lineDepartments = config.lineDepartments || []
  const businessCategoryReference = config.businessCategoryReference || []
  const headerMap = buildHeaderDefinitionMap()

  const buffer = typeof file?.arrayBuffer === 'function' ? await file.arrayBuffer() : file
  const { default: JSZip } = await import('jszip')
  const zip = await JSZip.loadAsync(buffer)
  const { sheetXml, sheetPath } = await readPrimarySheet(zip)
  const sharedStrings = parseSharedStrings(await zip.file('xl/sharedStrings.xml')?.async('string'))
  const dateStyleIndexes = parseDateStyleIndexes(await zip.file('xl/styles.xml')?.async('string'))
  const issues = []
  const embeddedGroups = options.embedded === false ? [] : await readSheetEmbeddedFiles(zip, sheetXml, sheetPath, (row, message) => {
    issues.push({ row, header: '附件', value: '', message })
  })

  const grid = parseSheetGrid(sheetXml, sharedStrings, dateStyleIndexes)
  const header = locateHeaderRow(grid, headerMap)

  const rows = []
  const droppedContentRowNumbers = new Set()
  const dataRowNumbers = [...grid.keys()].filter(rowNumber => rowNumber > header.rowNumber).sort((a, b) => a - b)
  for (const rowNumber of dataRowNumbers) {
    const rowCells = grid.get(rowNumber)
    const record = { rowNumber, data: {}, attachmentNames: [], attachmentFiles: [] }
    const reportIssue = (headerText, value, message) => {
      issues.push({ row: rowNumber, header: headerText, value: String(value ?? ''), message })
    }

    let businessTypeCode = ''
    let businessTypeRoot = null
    const categoryNames = { large: [], medium: [] }

    header.columns.forEach((definition, columnLetter) => {
      const cell = rowCells.get(columnLetter)
      const cellText = cell ? cell.text : ''
      const headerText = definition.header
      const setField = (value) => { if (definition.field) record.data[definition.field] = value }

      if (cellText === '') {
        if (definition.kind === 'businessLarge' || definition.kind === 'businessMedium' || definition.kind === 'lineDepartments') setField([])
        else setField('')
        return
      }

      switch (definition.kind) {
        case 'text':
          setField(cellText.trim())
          break
        case 'option': {
          const matched = matchOptionValue(lists[definition.list] || [], cellText)
          if (!matched.matched) {
            reportIssue(headerText, cellText, '未匹配到可选项，请按模板下拉选项填写')
            setField('')
          } else setField(matched.value)
          break
        }
        case 'amount':
          setField(normalizeAmountValue(cellText, message => reportIssue(headerText, cellText, message)))
          break
        case 'month': {
          const normalized = cell.isDateNumber ? normalizeMonthValue(cellText) || cellText : normalizeMonthValue(cellText)
          if (!normalized) {
            reportIssue(headerText, cellText, '日期格式不正确，应形如 2026-03 或 2026-03-01')
            setField('')
          } else setField(normalized)
          break
        }
        case 'departments': {
          const department = matchDepartment(departments, cellText)
          if (!department) {
            reportIssue(headerText, cellText, '未匹配到经办部门，请填写部门名称或组织编码')
            setField('')
          } else {
            setField(department.orgCode)
            record.data.基本信息_单位名称 = department.parentName || ''
            if (department.disabled) reportIssue(headerText, cellText, '该部门已禁止采购计划录入，请更换部门')
          }
          break
        }
        case 'businessType': {
          const matched = matchOptionValue(businessTypes, cellText)
          if (!matched.matched) {
            reportIssue(headerText, cellText, '未匹配到业务类型，请按分类目录门类填写')
            setField('')
          } else {
            businessTypeCode = matched.value
            businessTypeRoot = (businessTypes.find(item => String(item?.value) === String(matched.value)) || null)
            setField(matched.value)
          }
          break
        }
        case 'businessLarge':
        case 'businessMedium': {
          const names = splitMultiValueText(cellText)
          const target = definition.kind === 'businessLarge' ? 'large' : 'medium'
          categoryNames[target] = names
          break
        }
        case 'lineDepartments': {
          const values = []
          splitMultiValueText(cellText).forEach(name => {
            const matched = matchOptionValue(lineDepartments, name)
            if (!matched.matched) reportIssue(headerText, name, '未匹配到条线部门，请填写部门名称或组织编码')
            else values.push(matched.value)
          })
          setField(values)
          break
        }
        case 'attachments': {
          record.attachmentNames = splitMultiValueText(cellText)
          break
        }
        default:
          setField(cellText.trim())
          break
      }
    })

    // 分类层级在业务类型确定后统一解析，中文名与编码均可匹配；
    // 与表单一致：填了下级时上级自动取其父级路径。
    const categoryReferenceTree = businessCategoryReference.length ? businessCategoryReference : businessTypes
    const matchCategoryNames = (names, depth, headerText) => {
      const paths = []
      names.forEach(name => {
        const nodePaths = findCategoryPathsByLevel(categoryReferenceTree, businessTypeCode, name, depth)
        if (!nodePaths.length) {
          reportIssue(headerText, name, businessTypeRoot
            ? `在业务类型「${businessTypeRoot.label || businessTypeRoot.value}」下未匹配到该分类`
            : '业务类型未填写或未匹配，无法解析分类')
          return
        }
        nodePaths.forEach(path => paths.push(path))
      })
      return [...new Map(paths.map(path => [path.join('/'), path])).values()]
    }
    const largePaths = matchCategoryNames(categoryNames.large, 2, '业务大类')
    const mediumPaths = matchCategoryNames(categoryNames.medium, 3, '业务中类')
    if (categoryNames.large.length > 3) reportIssue('业务大类', categoryNames.large.join('、'), '最多只能选择3个业务大类')
    if (categoryNames.medium.length > 3) reportIssue('业务中类', categoryNames.medium.join('、'), '最多只能选择3个业务中类')
    record.data.基本信息_业务大类Code = mediumPaths.length
      ? [...new Map(mediumPaths.map(path => [path.slice(0, 2).join('/'), path.slice(0, 2)])).values()]
      : largePaths
    record.data.基本信息_业务中类Code = mediumPaths

    // 关联状态为“是”时保留 Excel 中的名称，由页面按历史采招结果列表自动匹配回填；缺名称时提示。
    if (record.data.采购属性信息_是否有关联同类型历史采招结果 === '是' && !record.data.采购属性信息_关联同类型历史采招结果Name) {
      reportIssue('关联同类型历史采招结果', '', '请填写历史采招结果名称，或导入后在页面中重新选择')
    }

    // 计划名称是表单必填项，但模板里只填了备注/附件等内容的行也按一条计划导入，
    // 名称留空并提示补填，由页面表单校验兜底；仅超出上限的行才整行跳过。
    if (!record.data.基本信息_计划名称) {
      reportIssue('计划名称', '', '缺少计划名称，请导入后在页面中补填')
    }
    if (rows.length >= planImportMaxRows) {
      reportIssue('计划名称', record.data.基本信息_计划名称, `超出单次最多 ${planImportMaxRows} 条的限制，该行未导入`)
      droppedContentRowNumbers.add(rowNumber)
      continue
    }
    rows.push(record)
  }

  bindEmbeddedFilesToRows(rows, embeddedGroups, (row, header, value, message) => {
    issues.push({ row, header, value: String(value ?? ''), message })
  }, droppedContentRowNumbers)

  return { rows, issues }
}

// 将问题列表格式化为用户可读文本，最多展示前 10 条。
export function formatPlanImportIssues(issues = []) {
  const lines = issues.slice(0, 10).map(issue => `${issue.row ? `第${issue.row}行 ` : ''}${issue.header}${issue.value ? `「${issue.value}」` : ''}${issue.message}`)
  if (issues.length > 10) lines.push(`…… 其余 ${issues.length - 10} 处问题未逐条展示`)
  return lines.join('\n')
}
