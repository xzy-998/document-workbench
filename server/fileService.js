import { createServer } from 'node:http'
import { createReadStream } from 'node:fs'
import { stat } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { resolve } from 'node:path'
import { validateDocumentFile } from '../src/shared/fileValidation.js'

// 格式映射：docx 为 Word，xlsx 为工作簿，pdf 为 PDF；均从明确的示例路径读取。
const fileTypes = {
  docx: { name: '原报告模板.docx', path: new URL('../public/examples/report-template.docx', import.meta.url), mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
  xlsx: { name: '原表格示例.xlsx', path: new URL('../public/examples/table-example.xlsx', import.meta.url), mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
  pdf: { name: '表单示例.pdf', path: new URL('../public/examples/form-example.pdf', import.meta.url), mime: 'application/pdf' },
}
const maxUploadBytes = 20 * 1024 * 1024

/** 返回 JSON 业务错误，避免异常文件流被前端作为成功文件下载。 */
const sendError = (response, status, message) => {
  if (response.destroyed || response.headersSent) return
  response.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' })
  response.end(JSON.stringify({ message }))
}

/** 设置真实文件类型和中文文件名，同时保留 ASCII 文件名兼容标准浏览器。 */
const setFileHeaders = (response, format, name, size) => response.writeHead(200, {
  'Content-Type': fileTypes[format].mime,
  'Content-Length': size,
  'Content-Disposition': `attachment; filename="download.${format}"; filename*=UTF-8''${encodeURIComponent(name)}`,
})

/** 有界收集上传内容，超出 20 MB 时停止缓存并返回业务错误。 */
const readUploadBody = async (request) => {
  let size = 0
  const chunks = []
  for await (const chunk of request) {
    size += chunk.length
    if (size <= maxUploadBytes + 64 * 1024) chunks.push(chunk)
  }
  if (size > maxUploadBytes + 64 * 1024) throw Object.assign(new Error('上传文件不能超过 20 MB'), { status: 413 })
  return Buffer.concat(chunks)
}

/** 提供原上传回传和文件流下载能力；上传仅在内存中处理，不保存用户文档。 */
export const createFileServer = () => createServer(async (request, response) => {
  response.setHeader('Access-Control-Allow-Origin', '*')
  response.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
  response.setHeader('Access-Control-Allow-Headers', 'Content-Type')
  response.setHeader('Access-Control-Expose-Headers', 'Content-Disposition, Content-Length')
  const url = new URL(request.url, 'http://127.0.0.1')
  try {
    if (request.method === 'OPTIONS') { response.writeHead(204); response.end(); return }
    if (request.method === 'GET' && url.pathname === '/health') {
      response.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' })
      response.end(JSON.stringify({ status: 'ready', maxUploadBytes }))
      return
    }
    if (request.method === 'GET' && url.pathname === '/file') {
      const format = url.searchParams.get('format') || 'xlsx'
      if (!Object.hasOwn(fileTypes, format)) { sendError(response, 400, '仅支持 DOCX、XLSX 和 PDF'); return }
      const entry = fileTypes[format], info = await stat(entry.path)
      setFileHeaders(response, format, entry.name, info.size)
      const stream = createReadStream(entry.path)
      // 文件已核实存在；传输中异常关闭连接，不发送二次响应头。
      stream.on('error', () => response.destroy())
      stream.pipe(response)
      return
    }
    if (request.method === 'POST' && url.pathname === '/upload') {
      if (!request.headers['content-type']?.startsWith('multipart/form-data')) { sendError(response, 400, '请使用 file 字段上传文件'); return }
      const body = await readUploadBody(request)
      let data
      try { data = await new Response(body, { headers: { 'Content-Type': request.headers['content-type'] } }).formData() }
      catch { sendError(response, 400, '上传表单格式不正确'); return }
      const file = data.get('file')
      if (!(file instanceof Blob) || !file.size) { sendError(response, 400, '请选择非空文件'); return }
      const format = file.name.split('.').pop().toLowerCase()
      if (!Object.hasOwn(fileTypes, format)) { sendError(response, 400, '仅支持 DOCX、XLSX 和 PDF'); return }
      try { await validateDocumentFile(file, { format, maxBytes: maxUploadBytes }) }
      catch (error) { sendError(response, error.status || 400, error.message); return }
      const bytes = Buffer.from(await file.arrayBuffer())
      setFileHeaders(response, format, file.name, bytes.length)
      response.end(bytes)
      return
    }
    sendError(response, 404, '接口不存在')
  } catch (error) {
    sendError(response, error.status || 500, error.code === 'ENOENT' ? '示例文件不存在' : error.message)
  }
})

// 被测试脚本导入时不启动端口，直接执行此文件才启动本地服务。
if (process.argv[1] && fileURLToPath(import.meta.url) === resolve(process.argv[1])) {
  const port = Number(process.env.documentServicePort || 3001)
  const server = createFileServer()
  server.listen(port, '127.0.0.1', () => console.log(`文件服务：http://127.0.0.1:${port}`))
  server.on('error', (error) => { console.error(`文件服务启动失败：${error.message}`); process.exitCode = 1 })
}
