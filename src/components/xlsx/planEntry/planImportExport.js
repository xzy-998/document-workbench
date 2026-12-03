// 计划明细审批导出：生成与导入模板同格式的 XLSX，数据行写回中文展示值，
// 每行附件以内嵌 OLE 对象写入“附件”列，导出文件可直接二次导入。
// 移植自采招平台 planImportExport.mjs，jszip 改为按需加载并支持关闭内嵌附件写入。

import {
  planImportColumnDefs, planImportSheetName, planImportGuideSheetName, planImportDepartmentSheetName,
  planImportCategorySheetName, planImportOptionsSheetName, planImportCascadeSheetName,
  allocateOptionColumns, createDataValidationsXml, createHeaderRowXml, createStylesXml,
  createOptionsSheetXml, createGuideSheetXml, createDepartmentSheetXml, createCategorySheetXml,
  buildBusinessCascadeLists, createCascadeSheetXml, createCascadeDefinedNamesXml, createCascadeValidationsXml,
  createInvalidCategoryFlagXml,
  escapeXml, getExcelColumnName,
} from './planImportTemplate.js'
import { buildAttachmentIconPng, buildOlePackageBin } from './planOlePackage.js'

const xlsxMimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

// 按值匹配选项并返回中文标签，未匹配返回 null 由调用方决定回退值。
function findOptionLabel(options, value) {
  if (value === undefined || value === null || value === '') return null
  const matched = (options || []).find(item => item !== null && item !== undefined && String(item?.value ?? item?.orgCode ?? item) === String(value))
  if (!matched) return null
  return String(matched?.label ?? matched?.orgName ?? matched?.orgText ?? matched ?? '')
}

// 将布尔与 0/1 归一为“是/否”，与页面展示保持一致。
function normalizeYesNoValue(value) {
  if (value === true || value === 'true' || value === 1 || value === '1') return '是'
  if (value === false || value === 'false' || value === 0 || value === '0') return '否'
  return value
}

// 分类路径编码转名称：业务大类取路径第 2 级，业务中类取第 3 级；
// 编码在目录中找不到时把末位原样写出（可能是已填名称），保证不丢内容。
function categoryLabelForDepth(value, depth, referenceTree) {
  const paths = Array.isArray(value) ? value : [value]
  return paths.map(path => {
    const labels = []
    if (Array.isArray(path)) {
      let current = null
      for (const code of path) {
        const candidates = current ? current.children : referenceTree
        const found = (candidates || []).find(item => String(item?.value) === String(code))
        if (!found) break
        current = found
        labels.push(String(found.label ?? found.value))
      }
    }
    if (labels.length) return labels[depth - 1] || labels[labels.length - 1] || ''
    const fallback = Array.isArray(path) ? path[path.length - 1] : path
    return fallback === undefined || fallback === null ? '' : String(fallback)
  }).filter(Boolean).join('、')
}

/*
 * 将页面计划行映射为导入模板列的单元格值（与 planImportColumnDefs 顺序一致）。
 * 枚举、部门、业务类型、条线写中文名称（导入解析器按名称回匹配），金额写数字，
 * 附件写原始文件名文本；行内如有内嵌附件，导入时以真实文件优先，文本仅作记录。
 */
export function buildPlanImportCellValues(row, config = {}) {
  const lists = config.lists || {}
  const departments = config.departments || []
  const businessTypes = config.businessTypes || []
  const lineDepartments = config.lineDepartments || []
  const categoryReference = (config.businessCategoryReference || []).length ? config.businessCategoryReference : businessTypes

  return planImportColumnDefs.map(def => {
    if (def.kind === 'attachments') {
      const files = Array.isArray(row?.其他信息_附件) ? row.其他信息_附件 : []
      const names = files.map(file => String(file?.fileOriginName || file?.name || '')).filter(Boolean)
      return names.join('、')
    }
    const value = row?.[def.field]
    if (def.field === undefined || value === undefined || value === null || value === '') return ''
    if (def.kind === 'amount') {
      const amount = Number(String(value).replace(/[,\s，]/g, ''))
      return Number.isFinite(amount) ? amount : ''
    }
    if (def.kind === 'text' || def.kind === 'month' || def.kind === 'historyResult') return String(value)
    if (def.kind === 'option') {
      const normalized = normalizeYesNoValue(value)
      return findOptionLabel(lists[def.list] || [], normalized) ?? String(normalized)
    }
    if (def.kind === 'departments') {
      const department = departments.find(item => String(item?.orgCode) === String(value))
      return department ? String(department.orgText || department.orgName || department.orgCode) : String(value)
    }
    if (def.kind === 'businessType') return findOptionLabel(businessTypes, value) ?? String(value)
    if (def.kind === 'businessLarge') return categoryLabelForDepth(value, 2, categoryReference)
    if (def.kind === 'businessMedium') return categoryLabelForDepth(value, 3, categoryReference)
    if (def.kind === 'lineDepartments') {
      const codes = Array.isArray(value) ? value : String(value).split(/[、；;，,]/)
      return codes.map(code => findOptionLabel(lineDepartments, code) ?? String(code)).filter(Boolean).join('、')
    }
    return String(value)
  })
}

/*
 * 组装内嵌附件的全部部件：VML 图标层、oleObjects、rels、embeddings、图标。
 * 结构按 WPS/Excel“由文件创建（显示为图标）”的真实产物逐字复刻：
 * 图标画在 legacyDrawing 的 VML v:shape（v:imagedata 引用共享 PNG），
 * oleObject 带 dvAspect=DVASPECT_ICON，objectPr 锚定单元格并提供同一图标，
 * drawing1.xml 隐藏占位形状对显示无关紧要，故不生成。
 */
function buildOleParts(attachments) {
  if (!attachments.length) return null
  const attachmentColumnIndex = planImportColumnDefs.findIndex(def => def.kind === 'attachments')
  const attachmentColumnNumber = attachmentColumnIndex + 1
  const shapeBaseId = 1025
  const emuPerPixel = 9525
  const iconSizePx = 24
  const iconSizeEmu = iconSizePx * emuPerPixel
  const perRowOffsets = new Map()
  const anchors = attachments.map(attachment => {
    const columnOffsetPx = (perRowOffsets.get(attachment.xmlRow) || 0) * (iconSizePx + 2)
    perRowOffsets.set(attachment.xmlRow, (perRowOffsets.get(attachment.xmlRow) || 0) + 1)
    return { ...attachment, column: attachmentColumnNumber - 1, columnOffsetPx }
  })
  // VML：图标形状，x:Anchor 供 Excel/WPS 定位，导入解析器也按它绑定行。
  const shapesXml = anchors.map((anchor, index) => {
    const shapeId = shapeBaseId + index
    const marginLeftPt = (anchor.columnOffsetPx * 0.75).toFixed(2)
    return `<v:shape id="_x0000_s${shapeId}" o:spt="75" type="#_x0000_t75" style="position:absolute;left:0pt;top:0pt;margin-left:${marginLeftPt}pt;margin-top:2pt;height:${iconSizePx * 0.75}pt;width:${iconSizePx * 0.75}pt;" o:ole="t" fillcolor="#FFFFFF" filled="t" o:preferrelative="t" stroked="t" coordsize="21600,21600"><v:path/><v:fill on="t" color2="#FFFFFF" focussize="0,0"/><v:stroke color="#000000" miterlimit="8" joinstyle="miter"/><v:imagedata o:relid="rIdVml1" o:title=""/><o:lock v:ext="edit" aspectratio="t"/><x:ClientData ObjectType="Pict"><x:SizeWithCells/><x:Anchor>${anchor.column},${anchor.columnOffsetPx},${anchor.xmlRow},0,${anchor.column},${anchor.columnOffsetPx + iconSizePx},${anchor.xmlRow},${iconSizePx}</x:Anchor></x:ClientData></v:shape>`
  }).join('')
  const vmlXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xml xmlns:oa="urn:schemas-microsoft-com:office:activation" xmlns:p="urn:schemas-microsoft-com:office:powerpoint" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/><v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/><v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/><v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>${shapesXml}</xml>`
  // drawing1.xml：每个对象的隐藏占位形状（a14 compatExt），与 WPS 产物一致。
  const drawingAnchorsXml = anchors.map((anchor, index) => {
    const shapeId = shapeBaseId + index
    const columnOffsetEmu = anchor.columnOffsetPx * emuPerPixel
    return `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>${anchor.column}</xdr:col><xdr:colOff>${columnOffsetEmu}</xdr:colOff><xdr:row>${anchor.xmlRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${anchor.column}</xdr:col><xdr:colOff>${columnOffsetEmu + iconSizeEmu}</xdr:colOff><xdr:row>${anchor.xmlRow}</xdr:row><xdr:rowOff>${iconSizeEmu}</xdr:rowOff></xdr:to><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="${shapeId}" name="Object ${index + 1}" hidden="1"><a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt spid="_x0000_s${shapeId}"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${iconSizeEmu}" cy="${iconSizeEmu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Choice><mc:Fallback/></mc:AlternateContent>`
  }).join('')
  const drawingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${drawingAnchorsXml}</xdr:wsDr>`
  // oleObjects：Choice(x14) 内带 objectPr 锚点与图标关系，Fallback 保持简单兼容。
  const oleObjectsXml = anchors.map((anchor, index) => {
    const shapeId = shapeBaseId + index
    const columnOffsetEmu = anchor.columnOffsetPx * emuPerPixel
    const from = `<from><xdr:col>${anchor.column}</xdr:col><xdr:colOff>${columnOffsetEmu}</xdr:colOff><xdr:row>${anchor.xmlRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></from>`
    const to = `<to><xdr:col>${anchor.column}</xdr:col><xdr:colOff>${columnOffsetEmu + iconSizeEmu}</xdr:colOff><xdr:row>${anchor.xmlRow}</xdr:row><xdr:rowOff>${iconSizeEmu}</xdr:rowOff></to>`
    return `<mc:AlternateContent><mc:Choice Requires="x14"><oleObject shapeId="${shapeId}" progId="Package" r:id="rIdOle${index + 1}" dvAspect="DVASPECT_ICON"><objectPr defaultSize="0" r:id="rIdImg1"><anchor moveWithCells="1">${from}${to}</anchor></objectPr></oleObject></mc:Choice><mc:Fallback><oleObject shapeId="${shapeId}" progId="Package" r:id="rIdOle${index + 1}" dvAspect="DVASPECT_ICON"/></mc:Fallback></mc:AlternateContent>`
  }).join('')
  return {
    iconPng: buildAttachmentIconPng(),
    embeddings: anchors.map((anchor, index) => ({
      path: `xl/embeddings/oleObject${index + 1}.bin`,
      bin: buildOlePackageBin(anchor.name, anchor.bytes),
    })),
    oleObjectsXml,
    drawingXml,
    vmlXml,
    vmlRelsXml: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdVml1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/planAttachmentIcon.png"/></Relationships>',
    sheetRelsXml: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>' + anchors.map((anchor, index) => `<Relationship Id="rIdOle${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/oleObject${index + 1}.bin"/>`).join('') + '<Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/planAttachmentIcon.png"/></Relationships>',
    extraContentTypesXml: '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/><Default Extension="png" ContentType="image/png"/>',
  }
}

/*
 * 生成可二次导入的计划明细导出文件 Blob。
 * records：[{ cells: 与 planImportColumnDefs 对齐的单元格值, files: [{ name, bytes }] }]
 * config：与导入模板一致 { lists, departments, businessTypes, lineDepartments, businessCategoryReference }
 * options.embedded 为 false 时附件只写文件名文本，不生成内嵌对象。
 */
export async function createPlanImportFormatBlob(records, config = {}, options = {}) {
  const { default: JSZip } = await import('jszip')
  const safeRecords = (Array.isArray(records) ? records : []).map(record => ({
    cells: Array.isArray(record?.cells) ? record.cells : [],
    files: options.embedded === false ? [] : (Array.isArray(record?.files) ? record.files : [])
      .map(file => ({
        name: String(file?.name || '附件'),
        bytes: file?.bytes instanceof Uint8Array ? file.bytes : new Uint8Array(file?.bytes || []),
      }))
      .filter(file => file.bytes.length),
  }))
  const normalizedConfig = {
    lists: config.lists || {},
    departments: config.departments || [],
    businessTypes: config.businessTypes || [],
    lineDepartments: config.lineDepartments || [],
    businessCategoryReference: config.businessCategoryReference || [],
    historyResultNames: config.historyResultNames || [],
  }
  const allocations = allocateOptionColumns(normalizedConfig)
  const cascadeLists = buildBusinessCascadeLists(normalizedConfig)
  const headerRowXml = createHeaderRowXml(planImportColumnDefs.map(column => column.header))
  const dataRowXml = safeRecords.map((record, index) => {
    const rowNumber = index + 2
    const cells = planImportColumnDefs.map((def, columnIndex) => {
      const value = record.cells[columnIndex]
      const reference = `${getExcelColumnName(columnIndex + 1)}${rowNumber}`
      if (typeof value === 'number' && Number.isFinite(value)) return `<c r="${reference}" t="n"><v>${value}</v></c>`
      const text = value === undefined || value === null ? '' : String(value)
      if (!text) return ''
      return `<c r="${reference}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(text)}</t></is></c>`
    }).join('')
    return `<row r="${rowNumber}">${cells}</row>`
  }).join('')

  const attachments = []
  safeRecords.forEach((record, index) => {
    record.files.forEach(file => attachments.push({ ...file, xmlRow: index + 1 }))
  })
  const oleParts = buildOleParts(attachments)

  const colsXml = `<cols>${planImportColumnDefs.map((column, index) => `<col min="${index + 1}" max="${index + 1}" width="${column.width}" customWidth="1"/>`).join('')}</cols>`
  const lastColumn = getExcelColumnName(planImportColumnDefs.length)
  const lastRowNumber = Math.max(1, safeRecords.length + 1)
  const sheetViewsXml = '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
  // 命名空间与参照文件一致：xdr 供 oleObject 锚点、x14/mc 供 Choice 分支使用。
  const worksheetRootXml = '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
  const drawingReferenceXml = oleParts ? '<drawing r:id="rId1"/><legacyDrawing r:id="rId2"/>' : ''
  const worksheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${worksheetRootXml}<dimension ref="A1:${lastColumn}${lastRowNumber}"/>${sheetViewsXml}<sheetFormatPr defaultRowHeight="14"/>${colsXml}<sheetData>${headerRowXml}${dataRowXml}</sheetData>${createInvalidCategoryFlagXml()}${createDataValidationsXml(allocations, createCascadeValidationsXml(normalizedConfig, allocations, cascadeLists))}${drawingReferenceXml}${oleParts ? `<oleObjects>${oleParts.oleObjectsXml}</oleObjects>` : ''}</worksheet>`

  const sheets = [
    { name: planImportSheetName, xml: worksheetXml },
    { name: planImportGuideSheetName, xml: createGuideSheetXml() },
    { name: planImportDepartmentSheetName, xml: createDepartmentSheetXml(normalizedConfig.departments) },
    { name: planImportCategorySheetName, xml: createCategorySheetXml(normalizedConfig.businessCategoryReference || normalizedConfig.businessTypes) },
    { name: planImportOptionsSheetName, xml: createOptionsSheetXml(allocations), hidden: true },
    ...(cascadeLists.length ? [{ name: planImportCascadeSheetName, xml: createCascadeSheetXml(cascadeLists), hidden: true }] : []),
  ]

  const contentTypesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + sheets.map((sheet, index) => `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') + (oleParts ? oleParts.extraContentTypesXml : '') + '</Types>'
  const rootRelationshipsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheets.map((sheet, index) => `<sheet name="${escapeXml(sheet.name)}" sheetId="${index + 1}"${sheet.hidden ? ' state="hidden"' : ''} r:id="rId${index + 1}"/>`).join('')}</sheets>${createCascadeDefinedNamesXml(cascadeLists)}</workbook>`
  const workbookRelationshipsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + sheets.map((sheet, index) => `<Relationship Id="rId${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`).join('') + `<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`

  const zip = new JSZip()
  zip.file('[Content_Types].xml', contentTypesXml)
  zip.file('_rels/.rels', rootRelationshipsXml)
  zip.file('xl/workbook.xml', workbookXml)
  zip.file('xl/_rels/workbook.xml.rels', workbookRelationshipsXml)
  zip.file('xl/styles.xml', createStylesXml())
  sheets.forEach((sheet, index) => zip.file(`xl/worksheets/sheet${index + 1}.xml`, sheet.xml))
  if (oleParts) {
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', oleParts.sheetRelsXml)
    zip.file('xl/drawings/drawing1.xml', oleParts.drawingXml)
    zip.file('xl/drawings/vmlDrawing1.vml', oleParts.vmlXml)
    zip.file('xl/drawings/_rels/vmlDrawing1.vml.rels', oleParts.vmlRelsXml)
    zip.file('xl/media/planAttachmentIcon.png', oleParts.iconPng)
    oleParts.embeddings.forEach(embedding => zip.file(embedding.path, embedding.bin))
  }
  return zip.generateAsync({ type: 'blob', mimeType: xlsxMimeType })
}
