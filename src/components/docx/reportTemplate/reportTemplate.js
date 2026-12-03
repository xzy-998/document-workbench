/** 使用原报告模板的确定字段生成报告，图片严格按标识查询并保持各自尺寸。 */
export const fillReportTemplate = async (template, data, images, features) => {
  const [{ default: Docxtemplater }, { default: PizZip }] = await Promise.all([import('docxtemplater'), import('pizzip')])
  const modules = []
  if (features.images && images.length) {
    const { default: ImageModule } = await import('docxtemplater-image-module-free')
    /** 获取模板中明确引用的图片，缺失时直接报告错误。 */
    const findImage = (id) => {
      const image = images.find((item) => item.id === id)
      if (!image) throw new Error(`图片不存在：${id}`)
      return image
    }
    modules.push(new ImageModule({ centered: false, getImage: (id) => findImage(id).bytes, getSize: (_bytes, id) => { const image = findImage(id); return [image.width, image.height] } }))
  }
  const wordData = {
    name: data.name,
    textarea: features.lines ? data.textarea.split('\n') : [data.textarea.replace(/\n/g, ' ')],
    thinglist: features.items ? data.thinglist : [],
    imglist: features.images ? images.map((image) => ({ imgUrl: image.id })) : [],
  }
  const document = new Docxtemplater(new PizZip(await template.arrayBuffer()), { paragraphLoop: true, linebreaks: true, modules })
  document.render(wordData)
  return document.getZip().generate({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' })
}
