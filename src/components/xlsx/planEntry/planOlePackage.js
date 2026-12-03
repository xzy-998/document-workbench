/*
 * 将任意文件包装为 OLE 复合文档（CFB），作为 Excel“包”（progId=Package）内嵌对象写入 xlsx。
 * 结构与 WPS/Excel 由文件创建的内嵌对象一致：\u0001Ole10Native 流承载 Ole10Native 布局的
 * 文件名与内容，另附 \u0001CompObj、\u0001Ole 两个标准流；真实附件名（可能含中文）以
 * UTF-16LE 存入自定义 \u0001FileName 流，导入解析器优先读取该流还原名称。
 * 所有流统一填充到 4096 字节以上按普通扇区存储，避免 mini stream/mini FAT。
 */

const sectorSize = 512
const endOfChain = 0xFFFFFFFE
const freeSector = 0xFFFFFFFF
const fatSectorMarker = 0xFFFFFFFD
const miniStreamCutoff = 4096
const cfbSignature = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]

// 将字符串编码为 UTF-16LE 字节。
function utf16LeBytes(text) {
  const bytes = new Uint8Array(text.length * 2)
  const view = new DataView(bytes.buffer)
  for (let index = 0; index < text.length; index += 1) view.setUint16(index * 2, text.charCodeAt(index), true)
  return bytes
}

// 生成 Ole10Native 的双 NUL 结尾安全名：去除 Windows 非法字符，非 ASCII 字符替换为下划线。
export function asciiSafeAttachmentName(name) {
  const base = String(name || '').replace(/[\\/:*?"<>|\r\n\t]/g, ' ').trim()
  const safe = base.replace(/[^\x20-\x7E]/g, '_').trim()
  return (safe || 'attachment').slice(0, 200)
}

/*
 * Ole10Native 的文件名字段是 ANSI 编码（中文系统即 GBK）。浏览器没有 GBK 编码器，
 * 但有 GBK 解码器——枚举全部 GBK 双字节编码并解码，反推出 Unicode→GBK 映射表，
 * 首次遇到非 ASCII 字符时惰性构建（约 2.4 万次解码，几十毫秒），零静态资源。
 */
let gbkEncodeMap = null
function getGbkEncodeMap() {
  if (gbkEncodeMap) return gbkEncodeMap
  const map = new Map()
  const decoder = new TextDecoder('gbk')
  const bytes = new Uint8Array(2)
  for (let high = 0x81; high <= 0xFE; high += 1) {
    for (let low = 0x40; low <= 0xFE; low += 1) {
      if (low === 0x7F) continue
      bytes[0] = high
      bytes[1] = low
      const text = decoder.decode(bytes)
      if (text && text !== '�' && !map.has(text)) map.set(text, [high, low])
    }
  }
  gbkEncodeMap = map
  return map
}

// 将字符串编码为 Ole10Native 使用的 ANSI(GBK) 字节：ASCII 直通，汉字查表，超出 GBK 的字符替换为下划线。
export function ansiBytes(text) {
  const source = String(text || '')
  const out = []
  for (const character of source) {
    const code = character.codePointAt(0)
    if (code < 0x80) { out.push(code); continue }
    const pair = getGbkEncodeMap().get(character)
    if (pair) out.push(pair[0], pair[1])
    else out.push(0x5F)
  }
  return new Uint8Array(out)
}

// Ole10Native 流：DWORD 总长 + WORD 标记(0x0002) + ASCIZ 标签 + ASCIZ 路径 +
// 4 字节保留(与 WPS 产物一致取 00 00 03 00) + DWORD 临时路径长度 + 临时路径 + NUL +
// DWORD 数据长度 + 数据。文件名字段为 ANSI(GBK) 编码，直接写原始附件名；
// 临时路径必须指向普通用户可写目录（激活时写临时文件用），
// 不能用 C:\Windows\Temp（无写权限会报“不能启动此对象的源应用程序”）。
function buildOle10NativeStream(fileName, data) {
  const labelBytes = ansiBytes(fileName)
  // path/tempPath 都指向同一可写完整路径（WPS 的 path 为正斜杠原路径、tempPath 为反斜杠临时路径）。
  const pathBytes = ansiBytes(`C:/Users/Public/Documents/${fileName}`)
  const tempPathBytes = ansiBytes(`C:\\Users\\Public\\Documents\\${fileName}`)
  const bodyParts = []
  const flags = new Uint8Array(2)
  new DataView(flags.buffer).setUint16(0, 0x0002, true)
  bodyParts.push(flags, labelBytes, new Uint8Array(1), pathBytes, new Uint8Array(1), new Uint8Array([0x00, 0x00, 0x03, 0x00]))
  const tempPathLength = new Uint8Array(4)
  new DataView(tempPathLength.buffer).setUint32(0, tempPathBytes.length, true)
  bodyParts.push(tempPathLength, tempPathBytes, new Uint8Array(1))
  const dataSize = new Uint8Array(4)
  new DataView(dataSize.buffer).setUint32(0, data.length, true)
  bodyParts.push(dataSize, data)
  const bodyLength = bodyParts.reduce((sum, part) => sum + part.length, 0)
  const stream = new Uint8Array(bodyLength + 4)
  const view = new DataView(stream.buffer)
  view.setUint32(0, bodyLength, true)
  let offset = 4
  bodyParts.forEach(part => { stream.set(part, offset); offset += part.length })
  return stream
}

// CompObj 流：与 WPS 产物逐字节一致（用户类型 OLE Package + Package 剪贴板串 + OLE1 尾缀）。
function buildCompObjStream() {
  return new Uint8Array([
    0x01, 0x00, 0xFE, 0xFF, 0x03, 0x0A, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF,
    0x0C, 0x00, 0x03, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46,
    0x0C, 0x00, 0x00, 0x00,
    0x4F, 0x4C, 0x45, 0x20, 0x50, 0x61, 0x63, 0x6B, 0x61, 0x67, 0x65, 0x00,
    0x00, 0x00, 0x00, 0x00,
    0x08, 0x00, 0x00, 0x00,
    0x50, 0x61, 0x63, 0x6B, 0x61, 0x67, 0x65, 0x00,
    0xF4, 0x39, 0xB2, 0x71, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
  ])
}

// ObjInfo 流：与 WPS 产物一致的 6 字节（OLE 激活所需）。
function buildObjInfoStream() {
  return new Uint8Array([0x40, 0x00, 0x03, 0x00, 0x01, 0x00])
}

// 生成 128 字节目录项。
function createDirectoryEntry(name, { type, left = freeSector, right = freeSector, child = freeSector, startSector = endOfChain, size = 0 }) {
  const entry = new Uint8Array(128)
  const nameBytes = utf16LeBytes(name)
  entry.set(nameBytes.subarray(0, 62), 0)
  const view = new DataView(entry.buffer)
  view.setUint16(64, Math.min(64, nameBytes.length + 2), true)
  view.setUint8(66, type)
  view.setUint8(67, 1)
  view.setUint32(68, left >>> 0, true)
  view.setUint32(72, right >>> 0, true)
  view.setUint32(76, child >>> 0, true)
  view.setUint32(116, startSector >>> 0, true)
  view.setUint32(120, size, true)
  return entry
}

// 将流统一填充到 4096 字节（mini stream 截断值）以上，全部按普通扇区存储。
function padStreamBytes(bytes) {
  const paddedLength = Math.max(miniStreamCutoff, Math.ceil(bytes.length / sectorSize) * sectorSize)
  const padded = new Uint8Array(paddedLength)
  padded.set(bytes, 0)
  return padded
}

// 组装 CFB 复合文档：文件头 + 各流扇区 + 目录扇区 + FAT 扇区。
function buildCfbDocument(streams) {
  const padded = streams.map(stream => ({ name: stream.name, bytes: padStreamBytes(stream.bytes) }))
  const sectorsPerStream = padded.map(stream => stream.bytes.length / sectorSize)
  const directorySectors = Math.ceil((1 + padded.length) * 128 / sectorSize)
  // FAT 扇区自身也占扇区，总数与 FAT 扇区数互相依赖，迭代到收敛。
  let fatSectorCount = 1
  let totalSectorCount = 0
  for (;;) {
    totalSectorCount = sectorsPerStream.reduce((sum, count) => sum + count, 0) + directorySectors + fatSectorCount
    const requiredFatSectorCount = Math.ceil(totalSectorCount / (sectorSize / 4))
    if (requiredFatSectorCount === fatSectorCount) break
    fatSectorCount = requiredFatSectorCount
  }

  const fat = new Array(totalSectorCount).fill(freeSector)
  let nextSector = 0
  const streamStartSectors = []
  padded.forEach((stream, index) => {
    streamStartSectors.push(nextSector)
    const count = sectorsPerStream[index]
    for (let position = 0; position < count; position += 1) {
      fat[nextSector] = position === count - 1 ? endOfChain : nextSector + 1
      nextSector += 1
    }
  })
  const directoryStartSector = nextSector
  for (let position = 0; position < directorySectors; position += 1) {
    fat[nextSector] = position === directorySectors - 1 ? endOfChain : nextSector + 1
    nextSector += 1
  }
  const fatStartSector = nextSector
  for (let position = 0; position < fatSectorCount; position += 1) {
    fat[nextSector] = fatSectorMarker
    nextSector += 1
  }

  // 目录项：根目录 + 各流，兄弟关系用 right 链串联，根目录 child 指向首条流。
  // 注意：目录兄弟链的终止符是 NOSTREAM(0xFFFFFFFF)，ENDOFCHAIN 仅用于扇区链。
  const directoryBytes = new Uint8Array(directorySectors * sectorSize)
  const entries = [
    createDirectoryEntry('Root Entry', { type: 5, child: 1 }),
    ...padded.map((stream, index) => createDirectoryEntry(stream.name, {
      type: 2,
      right: index + 1 < padded.length ? index + 2 : freeSector,
      startSector: streamStartSectors[index],
      size: stream.bytes.length,
    })),
  ]
  entries.forEach((entry, index) => directoryBytes.set(entry, index * 128))

  const documentBytes = new Uint8Array(sectorSize + totalSectorCount * sectorSize)
  const view = new DataView(documentBytes.buffer)
  padded.forEach((stream, index) => documentBytes.set(stream.bytes, sectorSize + streamStartSectors[index] * sectorSize))
  documentBytes.set(directoryBytes, sectorSize + directoryStartSector * sectorSize)
  const fatOffset = sectorSize + fatStartSector * sectorSize
  for (let index = 0; index < totalSectorCount; index += 1) view.setUint32(fatOffset + index * 4, fat[index] >>> 0, true)

  cfbSignature.forEach((byte, index) => view.setUint8(index, byte))
  view.setUint16(0x18, 0x003E, true)
  view.setUint16(0x1A, 0x0003, true)
  view.setUint16(0x1C, 0xFFFE, true)
  view.setUint16(0x1E, 9, true)
  view.setUint16(0x20, 6, true)
  view.setUint32(0x28, 0, true)
  view.setUint32(0x2C, fatSectorCount, true)
  view.setUint32(0x30, directoryStartSector, true)
  view.setUint32(0x38, miniStreamCutoff, true)
  view.setUint32(0x3C, endOfChain, true)
  view.setUint32(0x40, 0, true)
  view.setUint32(0x44, endOfChain, true)
  view.setUint32(0x48, 0, true)
  for (let index = 0; index < 109; index += 1) {
    view.setUint32(0x4C + index * 4, index < fatSectorCount ? fatStartSector + index : freeSector, true)
  }
  return documentBytes
}

// 将附件文件打包为 OLE 内嵌对象 bin（流集合与 WPS 产物一致）。
// Ole10Native 的文件名字段以 GBK 编码写入原始附件名，激活打开的临时文件即显示原始名称。
export function buildOlePackageBin(fileName, fileBytes) {
  const data = fileBytes instanceof Uint8Array ? fileBytes : new Uint8Array(fileBytes || [])
  // Ole10Native 的 path/tempPath 会被激活端用作临时文件路径，需先去除 Windows 非法字符（中文名保留）。
  const displaySafe = String(fileName || 'attachment').replace(/[\\/:*?"<>|\r\n\t]/g, ' ').trim() || 'attachment'
  return buildCfbDocument([
    { name: '\u0001CompObj', bytes: buildCompObjStream() },
    { name: '\u0003ObjInfo', bytes: buildObjInfoStream() },
    { name: '\u0001Ole10Native', bytes: buildOle10NativeStream(displaySafe, data) },
    { name: '\u0001FileName', bytes: utf16LeBytes(String(fileName || displaySafe)) },
  ])
}

// PNG 块的 CRC32 校验表与计算。
const crc32Table = (() => {
  const table = new Uint32Array(256)
  for (let number = 0; number < 256; number += 1) {
    let value = number
    for (let bit = 0; bit < 8; bit += 1) value = value & 1 ? 0xEDB88320 ^ (value >>> 1) : value >>> 1
    table[number] = value >>> 0
  }
  return table
})()

function crc32(bytes) {
  let crc = 0xFFFFFFFF
  bytes.forEach(byte => { crc = crc32Table[(crc ^ byte) & 0xFF] ^ (crc >>> 8) })
  return (crc ^ 0xFFFFFFFF) >>> 0
}

function adler32(bytes) {
  let low = 1
  let high = 0
  bytes.forEach(byte => {
    low = (low + byte) % 65521
    high = (high + low) % 65521
  })
  return ((high << 16) | low) >>> 0
}

// 组装一个 PNG 数据块（长度 + 类型 + 数据 + CRC）。
function buildPngChunk(type, data) {
  const lengthBytes = new Uint8Array(4)
  new DataView(lengthBytes.buffer).setUint32(0, data.length)
  const body = new Uint8Array(4 + data.length)
  for (let index = 0; index < 4; index += 1) body[index] = type.charCodeAt(index)
  body.set(data, 4)
  const crcBytes = new Uint8Array(4)
  new DataView(crcBytes.buffer).setUint32(0, crc32(body))
  const chunk = new Uint8Array(lengthBytes.length + body.length + crcBytes.length)
  chunk.set(lengthBytes, 0)
  chunk.set(body, lengthBytes.length)
  chunk.set(crcBytes, lengthBytes.length + body.length)
  return chunk
}

// 用 deflate 的无压缩存储块包装原始字节（避免引入 zlib 依赖）。
function deflateStored(bytes) {
  const parts = []
  for (let offset = 0; offset < bytes.length || !parts.length; offset += 65535) {
    const slice = bytes.subarray(offset, offset + 65535)
    const header = new Uint8Array(5)
    header[0] = offset + 65535 >= bytes.length ? 1 : 0
    header[1] = slice.length & 0xFF
    header[2] = (slice.length >>> 8) & 0xFF
    header[3] = (~slice.length) & 0xFF
    header[4] = ((~slice.length) >>> 8) & 0xFF
    parts.push(header, slice)
    if (offset + 65535 >= bytes.length) break
  }
  return parts
}

// 生成 24×24 文档图标 PNG：白纸面、蓝色描边、右上折角与三条内容线。
export function buildAttachmentIconPng() {
  const size = 24
  const raw = new Uint8Array(size * (1 + size * 4))
  const setPixel = (x, y, red, green, blue, alpha = 255) => {
    if (x < 0 || y < 0 || x >= size || y >= size) return
    const offset = y * (1 + size * 4) + 1 + x * 4
    raw[offset] = red
    raw[offset + 1] = green
    raw[offset + 2] = blue
    raw[offset + 3] = alpha
  }
  for (let y = 2; y <= 21; y += 1) {
    for (let x = 3; x <= 20; x += 1) {
      // 右上折角：对角线右上角透明，斜边描蓝，下方浅蓝翻盖。
      if (x > 16 + (y - 2) && y <= 6) continue
      const foldEdge = y <= 6 && x - y === 14
      const foldFlap = y >= 3 && y <= 6 && x - y >= 14 && x <= 19
      const isBorder = y === 2 || y === 21 || x === 3 || (x === 20 && y >= 6)
      if (foldEdge || isBorder) setPixel(x, y, 47, 111, 224)
      else if (foldFlap) setPixel(x, y, 199, 220, 245)
      else setPixel(x, y, 255, 255, 255)
    }
  }
  const contentLineRows = [12, 15, 18]
  contentLineRows.forEach(y => {
    for (let x = 6; x <= 17; x += 1) setPixel(x, y, 47, 111, 224)
  })
  const ihdr = new Uint8Array(13)
  const ihdrView = new DataView(ihdr.buffer)
  ihdrView.setUint32(0, size)
  ihdrView.setUint32(4, size)
  ihdr[8] = 8
  ihdr[9] = 6
  const idat = new Uint8Array(2 + deflateStored(raw).reduce((sum, part) => sum + part.length, 0) + 4)
  idat[0] = 0x78
  idat[1] = 0x01
  let idatOffset = 2
  deflateStored(raw).forEach(part => { idat.set(part, idatOffset); idatOffset += part.length })
  new DataView(idat.buffer).setUint32(idatOffset, adler32(raw))
  const signature = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10])
  const chunks = [buildPngChunk('IHDR', ihdr), buildPngChunk('IDAT', idat), buildPngChunk('IEND', new Uint8Array(0))]
  const totalLength = signature.length + chunks.reduce((sum, chunk) => sum + chunk.length, 0)
  const png = new Uint8Array(totalLength)
  png.set(signature, 0)
  let pngOffset = signature.length
  chunks.forEach(chunk => { png.set(chunk, pngOffset); pngOffset += chunk.length })
  return png
}
