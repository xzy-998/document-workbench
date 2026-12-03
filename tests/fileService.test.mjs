import test, { before, after } from 'node:test'
import assert from 'node:assert/strict'
import { once } from 'node:events'
import { readFile } from 'node:fs/promises'
import { createFileServer } from '../server/fileService.js'
let server, base
before(async () => { server = createFileServer(); server.listen(0, '127.0.0.1'); await once(server, 'listening'); base = `http://127.0.0.1:${server.address().port}` })
after(async () => { await new Promise(resolve => server.close(resolve)) })

test('健康检查与跨域预检返回有效状态', async () => {
  const response = await fetch(`${base}/health`)
  assert.equal(response.status, 200); assert.equal((await response.json()).status, 'ready')
  assert.equal((await fetch(`${base}/upload`, { method: 'OPTIONS' })).status, 204)
})
for (const [format, name] of [['docx', 'report-template.docx'], ['xlsx', 'table-example.xlsx'], ['pdf', 'form-example.pdf']]) {
  test(`${format.toUpperCase()} 下载保持完整字节和中文文件名`, async () => {
    const response = await fetch(`${base}/file?format=${format}`)
    assert.equal(response.status, 200); assert.match(response.headers.get('content-disposition'), /filename\*=UTF-8/)
    assert.deepEqual(Buffer.from(await response.arrayBuffer()), await readFile(`public/examples/${name}`))
  })
}
test('上传中文 DOCX 回传文件名与字节一致', async () => {
  const bytes = await readFile('public/examples/report-template.docx'), body = new FormData()
  body.append('file', new Blob([bytes]), '中文合同.docx')
  const response = await fetch(`${base}/upload`, { method: 'POST', body })
  assert.equal(response.status, 200); assert.ok(response.headers.get('content-disposition').includes(encodeURIComponent('中文合同.docx')))
  assert.deepEqual(Buffer.from(await response.arrayBuffer()), bytes)
})
test('上传伪装 Word 后缀的文本必须拒绝', async () => {
  const body = new FormData(); body.append('file', new Blob(['伪装文件']), 'fake.docx')
  const response = await fetch(`${base}/upload`, { method: 'POST', body })
  assert.equal(response.status, 400)
  assert.match(response.headers.get('content-type'), /application\/json/)
})
test('上传超过 20MB 返回 413，空文件和缺失文件返回 400', async () => {
  const oversized = new FormData(); oversized.append('file', new Blob([new Uint8Array(20 * 1024 * 1024 + 1)]), 'large.pdf')
  assert.equal((await fetch(`${base}/upload`, { method: 'POST', body: oversized })).status, 413)
  const empty = new FormData(); empty.append('file', new Blob([]), 'empty.pdf')
  assert.equal((await fetch(`${base}/upload`, { method: 'POST', body: empty })).status, 400)
  assert.equal((await fetch(`${base}/upload`, { method: 'POST', body: new FormData() })).status, 400)
})
test('错误请求类型、错误格式及未知接口返回业务错误', async () => {
  assert.equal((await fetch(`${base}/file?format=exe`)).status, 400)
  assert.equal((await fetch(`${base}/missing`)).status, 404)
  assert.equal((await fetch(`${base}/upload`, { method: 'POST', body: 'invalid' })).status, 400)
})
