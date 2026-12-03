import test from 'node:test'
import assert from 'node:assert/strict'

test('历史记录撤销重做并隔离外部对象引用', async () => {
  const { createEditHistory } = await import('../src/shared/editHistory.js')
  const history = createEditHistory({ text: '' })
  const input = { text: '中文' }
  history.push(input)
  input.text = '被改动'
  history.push({ text: '第二次' })
  assert.deepEqual(history.undo(), { text: '中文' })
  assert.deepEqual(history.redo(), { text: '第二次' })
  assert.equal(history.canRedo, false)
  history.undo()
  history.push({ text: '新分支' })
  assert.equal(history.canRedo, false)
  assert.deepEqual(history.undo(), { text: '中文' })
})

test('历史记录去除重复快照，重置后不能回到其他文件', async () => {
  const { createEditHistory } = await import('../src/shared/editHistory.js')
  const history = createEditHistory({ value: 0 })
  history.push({ value: 0 })
  assert.equal(history.canUndo, false)
  history.push({ value: 1 })
  history.reset({ value: 10 })
  assert.equal(history.canUndo, false)
  assert.deepEqual(history.undo(), { value: 10 })
})
