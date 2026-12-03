// 迁自合同项目 contractTextPdf.ts 的 Code 128 B 编码和页面定位。
import { PDFDocument, rgb, StandardFonts } from 'pdf-lib'

/** 条形码和白底收紧至页顶36pt内，给原有页眉Logo保留间距。 */
const BARCODE_TOP = 4
const BARCODE_RIGHT = 8
const BARCODE_WIDTH = 168
const BARCODE_BAR_HEIGHT = 20
const BARCODE_TEXT_SIZE = 8
const BARCODE_TEXT_GAP = 2
const BARCODE_PAD = 2
const BARCODE_QUIET_MODULES = 10

/** 计算条形码白底区域在 PDF 用户坐标中的位置，保证页面旋转后仍显示在裁剪框右上角。 */
function getBarcodeBox(pageBox                                                         , rotation        , boxWidth        , boxHeight        )                           {
  const top = BARCODE_TOP - BARCODE_PAD
  const right = BARCODE_RIGHT - BARCODE_PAD
  if (rotation === 90) return { x: pageBox.x + top, y: pageBox.y + pageBox.height - right - boxHeight }
  if (rotation === 180) return { x: pageBox.x + right, y: pageBox.y + top }
  if (rotation === 270) return { x: pageBox.x + pageBox.width - top - boxWidth, y: pageBox.y + right }
  return { x: pageBox.x + pageBox.width - right - boxWidth, y: pageBox.y + pageBox.height - top - boxHeight }
}

/**
 * Code 128 条空宽度表，0-106 对应数据码、Start B 与 Stop。
 * Stop（106）为 7 段，其余为 6 段。
 */
const CODE128_PATTERNS = [
  '212222', '222122', '222221', '121223', '121322', '131222', '122213', '122312', '132212', '221213',
  '221312', '231212', '112232', '122132', '122231', '113222', '123122', '123221', '223211', '221132',
  '221231', '213212', '223112', '312131', '311222', '321122', '321221', '312212', '322112', '322211',
  '212123', '212321', '232121', '111323', '131123', '131321', '112313', '132113', '132311', '211313',
  '231113', '231311', '112133', '112331', '132131', '113123', '113321', '133121', '313121', '211331',
  '231131', '213113', '213311', '213131', '311123', '311321', '331121', '312113', '312311', '332111',
  '314111', '221411', '431111', '111224', '111422', '121124', '121421', '141122', '141221', '112214',
  '112412', '122114', '122411', '142112', '142211', '241211', '221114', '413111', '241112', '134111',
  '111242', '121142', '121241', '114212', '124112', '124211', '411212', '421112', '421211', '212141',
  '214121', '412121', '111143', '111341', '131141', '114113', '114311', '411113', '411311', '113141',
  '114131', '311141', '411131', '211412', '211214', '211232', '2331112',
]

/** 将 Code 128 B 文本编码为码值序列，含起始、校验和终止。 */
export function encodeCode128(text        )           {
  if (typeof text !== 'string' || !text.trim()) throw new Error('请填写条形码内容')
  const codes = [104]
  for (const char of text) {
    const value = char.charCodeAt(0) - 32
    if (value < 0 || value > 94) throw new Error('条形码内容包含不支持的字符')
    codes.push(value)
  }
  const checksum = codes.reduce((sum, code, index) => sum + code * (index === 0 ? 1 : index), 0) % 103
  codes.push(checksum, 106)
  return codes
}

/** 在 PDF 每一页右上角放置条形码，优先使用页面上方空白区域，避免遮挡正文。 */
export async function stampBarcodeOnPdf(pdfBytes            , barcodeText        )                      {
  const text = String(barcodeText || '').trim()
  if (!text) return pdfBytes

  const pdfDoc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true })
  const font = await pdfDoc.embedFont(StandardFonts.Helvetica)
  const codes = encodeCode128(text)
  const patterns = codes.map((code) => CODE128_PATTERNS[code] || '')
  const moduleCount = patterns.reduce((sum, pattern) => {
    return sum + [...pattern].reduce((total, item) => total + Number(item), 0)
  }, 0) + BARCODE_QUIET_MODULES * 2

  for (const page of pdfDoc.getPages()) {
    const cropBox = page.getCropBox()
    const rotation = ((page.getRotation().angle % 360) + 360) % 360
    const maxWidth = Math.max(96, cropBox.width - BARCODE_RIGHT - 24)
    const barcodeWidth = Math.min(BARCODE_WIDTH, maxWidth)
    const unit = barcodeWidth / moduleCount
    const boxWidth = barcodeWidth + BARCODE_PAD * 2
    const boxHeight = BARCODE_BAR_HEIGHT + BARCODE_TEXT_GAP + BARCODE_TEXT_SIZE + BARCODE_PAD * 2
    const box = getBarcodeBox(cropBox, rotation, boxWidth, boxHeight)
    const barX = box.x + BARCODE_PAD
    const barY = box.y + BARCODE_PAD + BARCODE_TEXT_GAP + BARCODE_TEXT_SIZE
    const textY = barY - BARCODE_TEXT_GAP - BARCODE_TEXT_SIZE
    let cursorX = barX + BARCODE_QUIET_MODULES * unit

    // 白底只覆盖条形码自身区域，并与正文保持固定间距，不再扩展到正文区域。
    page.drawRectangle({
      x: Math.max(cropBox.x, box.x),
      y: Math.max(cropBox.y, box.y),
      width: Math.min(cropBox.x + cropBox.width - Math.max(cropBox.x, box.x), boxWidth),
      height: Math.min(cropBox.y + cropBox.height - Math.max(cropBox.y, box.y), boxHeight),
      color: rgb(1, 1, 1),
    })

    patterns.forEach((pattern) => {
      let drawBar = true
      for (const item of pattern) {
        const barWidth = Number(item) * unit
        if (drawBar) {
          page.drawRectangle({
            x: cursorX,
            y: barY,
            width: Math.max(barWidth, 0.3),
            height: BARCODE_BAR_HEIGHT,
            color: rgb(0, 0, 0),
          })
        }
        cursorX += barWidth
        drawBar = !drawBar
      }
    })

    const textWidth = font.widthOfTextAtSize(text, BARCODE_TEXT_SIZE)
    const textX = barX + Math.max(0, (barcodeWidth - textWidth) / 2)
    page.drawText(text, {
      x: textX,
      y: textY,
      size: BARCODE_TEXT_SIZE,
      font,
      color: rgb(0, 0, 0),
    })
  }

  return pdfDoc.save()
}

