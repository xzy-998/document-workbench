import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile, access } from 'node:fs/promises'
import { createHash } from 'node:crypto'

test('旧工程统一到根目录且只保留一份运行配置', async () => {
  for (const directory of ['docx_js_', 'docxtemplater', 'xlsx_js_']) {
    await assert.rejects(access(directory), { code: 'ENOENT' })
  }
  const packageJson = JSON.parse(await readFile('package.json', 'utf8'))
  assert.equal(packageJson.name, 'document-workbench')
  await access('package-lock.json')
  await access('src/App.vue')
  await access('server/fileService.js')
})

test('全部旧素材均按清单保留，内容哈希一致', async () => {
  const inventory = JSON.parse(await readFile('docs/migration-inventory.json', 'utf8'))
  assert.equal(inventory.status, '已归并并通过素材哈希核对')
  assert.equal(inventory.assets.length, 15)
  for (const asset of inventory.assets) {
    const data = await readFile(asset.destination)
    assert.equal(createHash('sha256').update(data).digest('hex'), asset.sha256, asset.source)
  }
})
