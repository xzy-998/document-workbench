import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import JSZip from 'jszip'
import { generateDocument } from '../src/components/docx/generator/docxGenerator.js'
import { generateScheduleDocument } from '../src/components/docx/scheduleGenerator/scheduleDocument.js'
import { fillReportTemplate } from '../src/components/docx/reportTemplate/reportTemplate.js'
import { createStructureExample, inspectDocumentStructure } from '../src/components/docx/wordStructure/wordStructure.js'
import { createStyledTableWorkbook } from '../src/components/xlsx/styledTableExport/styledWorkbook.js'

test('DOCX 生成开关控制实际图片、表格、目录和页眉页脚', async () => {
  const form = { title: '生成回归', contractNo: '001', partyA: '中文公司', font: '宋体', fontSize: 12, description: '测试正文' }
  const features = { header: true, footer: true, headings: true, toc: true, textStyles: true, tables: true, mergedCells: true, lists: true, hyperlinks: true, bookmarks: true, images: true, pageBreak: true, landscape: true }
  const image = { bytes: await readFile('public/examples/report-image.png'), width: 120, height: 60 }
  const full = await JSZip.loadAsync(await (await generateDocument(form, features, image)).arrayBuffer())
  const xml = await full.file('word/document.xml').async('string')
  assert.ok(xml.includes('<w:tbl>')); assert.ok(xml.includes('TOC')); assert.ok(xml.includes('landscape'))
  assert.ok(full.file('word/header1.xml')); assert.ok(full.file('word/footer1.xml'))
  assert.ok(Object.keys(full.files).some(name => name.startsWith('word/media/') && !full.files[name].dir))
  const minimal = await JSZip.loadAsync(await (await generateDocument(form, {}, image)).arrayBuffer())
  const minimalXml = await minimal.file('word/document.xml').async('string')
  assert.equal(minimalXml.includes('<w:tbl>'), false); assert.equal(Boolean(minimal.file('word/header1.xml')), false)
})

test('原排班表生成合并、第二页、页眉图片和合法正文结构', async () => {
  const form = { title: '排班测试', subtitle: '副标题', header: '页眉', footer: '页脚', font: '宋体', fontSize: 10, color: '#25364B', fill: '#DDEBF7', borderColor: '#64748B', alignment: 'center', indent: 0, cellPadding: 100, rowHeight: 400, periods: ['日期', '早', '中', '晚', '备注'], weekdays: [['周一', '上班\n开会', '午休', '下班', '']], weekends: [['周六', '休息']] }
  const features = { header: true, footer: true, tables: true, multiline: true, weekendMerge: true, verticalMerge: true, images: true, headerImage: true, secondPage: true, styles: true, borders: true, links: true }
  const file = await generateScheduleDocument(form, features, { bytes: await readFile('public/examples/schedule-image.jpg'), width: 150, height: 75 })
  const zip = await JSZip.loadAsync(await file.arrayBuffer()), xml = await zip.file('word/document.xml').async('string')
  assert.ok(xml.includes('gridSpan')); assert.ok(xml.includes('vMerge')); assert.ok(xml.includes('第二张排班表'))
  assert.equal((await inspectDocumentStructure(file)).invalidRuns, 0)
})

test('原报告模板文字、循环及两张图片填充后无遗留变量', async () => {
  const template = new Blob([await readFile('public/examples/report-template.docx')])
  const images = await Promise.all(['report-photo.jpg', 'report-image.png'].map(async id => ({ id, bytes: await readFile(`public/examples/${id}`), width: 150, height: 80 })))
  const result = await fillReportTemplate(template, { name: '中文报告回归', textarea: '第一行\n第二行', thinglist: [{ name: '人员甲', thing: '上班' }] }, images, { lines: true, items: true, images: true })
  const zip = await JSZip.loadAsync(await result.arrayBuffer()), xml = await zip.file('word/document.xml').async('string')
  assert.ok(xml.includes('中文报告回归')); assert.ok(xml.includes('人员甲')); assert.ok(xml.includes('第一行')); assert.ok(xml.includes('第二行'))
  assert.equal(xml.includes('{name}'), false)
  assert.ok(Object.keys(zip.files).filter(name => name.startsWith('word/media/') && !zip.files[name].dir).length >= 2)
})

test('Word 正误结构检查准确区分故意错误的样本', async () => {
  assert.equal((await inspectDocumentStructure(await createStructureExample('correct'))).invalidRuns, 0)
  assert.equal((await inspectDocumentStructure(await createStructureExample('broken'))).invalidRuns, 1)
})

test('原样式表格保留文本 ID、数字零、行列尺寸和合并后的姓名', async () => {
  const form = { sheetName: '原表格', title: '测试', font: '宋体', fontSize: 12, fontColor: '#25364B', horizontal: 'center', fill: '#FFFFFF', columnWidth: 18, rowHeight: 28 }
  const workbook = await createStyledTableWorkbook([{ id: '0001', name: '中文姓名', amount1: 0, amount2: 2, amount3: 3 }], form, { styles: true, bold: true, italic: true, underline: true, wrap: true, borders: true, merges: true, dimensions: true })
  assert.equal(workbook.Sheets['原表格'].C4.v, 0)
  assert.equal(workbook.Sheets['原表格'].A4.v, '0001 / 中文姓名')
  assert.equal(workbook.Sheets['原表格']['!cols'][0].wch, 18)
  assert.equal(workbook.Sheets['原表格']['!rows'][0].hpt, 28)
})
