/** 下载本地生成的文件，并及时释放临时对象地址。 */
export const downloadFile = (blob, fileName) => {
  const address = URL.createObjectURL(blob)
  const anchor = document.createElement('a')
  anchor.href = address
  anchor.download = fileName
  anchor.click()
  window.setTimeout(() => URL.revokeObjectURL(address), 1000)
}
