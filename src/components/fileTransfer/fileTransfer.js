/** 请求文件服务，非成功状态直接显示接口返回的业务错误。 */
export const requestFileService = async (url, options = {}) => {
  const signal = options.signal ? AbortSignal.any([options.signal, AbortSignal.timeout(20000)]) : AbortSignal.timeout(20000)
  const response = await fetch(url, { ...options, signal })
  if (!response.ok) {
    const result = response.headers.get('content-type')?.includes('application/json') ? await response.json() : null
    throw new Error(result?.message || `文件服务请求失败（HTTP ${response.status}）`)
  }
  return response
}

/** 读取协议规定的 UTF-8 文件名及文件流，不猜测文件格式。 */
export const readServiceFile = async (response, format) => {
  const encodedName = response.headers.get('content-disposition')?.match(/filename\*=UTF-8''([^;]+)/i)?.[1]
  if (!encodedName) throw new Error('文件服务未返回 UTF-8 文件名')
  const name = decodeURIComponent(encodedName), file = await response.blob()
  if (!name.toLowerCase().endsWith(`.${format}`)) throw new Error(`服务返回的文件不是 ${format.toUpperCase()} 格式`)
  if (!file.size) throw new Error('文件服务返回了空文件')
  return { file, name }
}

/** 校验上传前与回传后的真实字节，防止只按文件名判断上传成功。 */
export const compareFileBytes = async (original, returned) => {
  if (original.size !== returned.size) return false
  const [left, right] = await Promise.all([original.arrayBuffer(), returned.arrayBuffer()])
  const originalBytes = new Uint8Array(left), returnedBytes = new Uint8Array(right)
  return originalBytes.every((value, index) => value === returnedBytes[index])
}
