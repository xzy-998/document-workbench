import { readdir, readFile } from 'node:fs/promises'
import path from 'node:path'
import { spawnSync } from 'node:child_process'
import { parse, compileScript, compileTemplate, compileStyle } from '@vue/compiler-sfc'

/** 收集执行命令所在应用的源文件，不扫描第三方依赖或其他项目。 */
const collectFiles = async (directory) => {
  const entries = await readdir(directory, { withFileTypes: true })
  const files = []
  for (const entry of entries) {
    const target = path.join(directory, entry.name)
    if (entry.isDirectory()) files.push(...(await collectFiles(target)))
    else if (/\.(vue|m?js|css)$/.test(entry.name)) files.push(target)
  }
  return files
}

const sourceDirectories = process.argv[2] ? [process.argv[2]] : ['src', 'server', 'scripts']
const files = (await Promise.all(sourceDirectories.map(collectFiles))).flat()
if (!process.argv[2]) files.push('vite.config.js')
let checkedComponents = 0
for (const file of files) {
  const source = await readFile(file, 'utf8')
  if (/\.m?js$/.test(file)) {
    const result = spawnSync(process.execPath, ['--check', file], { encoding: 'utf8' })
    if (result.status !== 0) throw new Error(result.stderr)
  }
  if (file.endsWith('.vue')) {
    const { descriptor, errors } = parse(source, { filename: file })
    if (errors.length) throw new Error(`${file}: ${errors.join('\n')}`)
    const script = compileScript(descriptor, { id: file })
    const template = compileTemplate({
      source: descriptor.template.content,
      filename: file,
      id: file,
      compilerOptions: { bindingMetadata: script.bindings },
    })
    if (template.errors.length) throw new Error(`${file}: ${template.errors.join('\n')}`)
    for (const style of descriptor.styles) {
      const result = compileStyle({ source: style.content, filename: file, id: file, scoped: style.scoped })
      if (result.errors.length) throw new Error(`${file}: ${result.errors.join('\n')}`)
    }
    checkedComponents++
  }
  if (/\b(?:row-gap|column-gap|gap)\s*:/.test(source)) throw new Error(`${file}: 不允许使用 gap 样式`)
}
console.log(`源文件检查通过：${checkedComponents} 个 Vue 组件，共 ${files.length} 个源文件`)
