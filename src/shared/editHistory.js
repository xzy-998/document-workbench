/** 保存有界的独立编辑快照，支持正文与工作簿撤销重做。 */
export const createEditHistory = (initial, limit = 100) => {
  let entries = [JSON.stringify(initial)], position = 0
  return {
    get canUndo() { return position > 0 },
    get canRedo() { return position < entries.length - 1 },
    /** 忽略重复值，新编辑清除原来的重做分支。 */
    push(value) {
      const entry = JSON.stringify(value)
      if (entry === entries[position]) return
      entries = [...entries.slice(0, position + 1), entry].slice(-limit)
      position = entries.length - 1
    },
    /** 返回上一条独立快照。 */
    undo() { if (position > 0) position--; return JSON.parse(entries[position]) },
    /** 返回下一条独立快照。 */
    redo() { if (position < entries.length - 1) position++; return JSON.parse(entries[position]) },
    /** 切换文件时清空历史，禁止恢复上一份文档。 */
    reset(value) { entries = [JSON.stringify(value)]; position = 0 },
  }
}
