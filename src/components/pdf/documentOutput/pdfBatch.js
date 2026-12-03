// 迁自合同项目同名工具，保留分页或批量处理规则。
/** 浏览器公开的 JS 堆统计；不包含全部画布、GPU 与浏览器进程内存。 */
                         
                        
                         
 

/** 缓存限制同时适用于没有公开内存统计的浏览器。 */
export const pdfCacheLimitBytes = 128 * 1024 * 1024

/** 读取堆占用和任务缓存，预留下一步渲染空间，超限时返回暂停原因。 */
export function getPdfMemoryStatus(
  retainedBytes        ,
  reserveBytes = 0,
  heap                       = (performance                                            ).memory || null,) {
  const validHeap = heap && Number.isFinite(heap.usedJSHeapSize)
    && Number.isFinite(heap.jsHeapSizeLimit) && heap.jsHeapSizeLimit > 0
  const usedBytes = validHeap ? heap.usedJSHeapSize : null
  const limitBytes = validHeap ? Math.min(heap.jsHeapSizeLimit * 0.7, 768 * 1024 * 1024) : null
  let pauseReason = ''
  // 已完成文件达到缓存上限时，先下载并释放文件，再继续生成。
  if (retainedBytes >= pdfCacheLimitBytes) {
    pauseReason = '已完成文件缓存达到 128 MB，请下载并释放缓存后继续。'
  } else if (usedBytes !== null && limitBytes !== null && usedBytes + reserveBytes >= limitBytes) {
    // 将即将分配的内存计入阈值，避免等到分配之后才发现不足。
    pauseReason = '浏览器内存接近阈值，请释放文件缓存或关闭其他页面后继续。'
  }
  return { usedBytes, limitBytes, pauseReason }
}

/** 逐份执行转换，完成一份立即交付；失败、暂停或取消均不清空已完成文件。 */
export async function runSequentialPdfBatch(options   
               
                 
                     
                                 
                                           
                                                 
 ) {
  for (let index = options.startAt + 1; index <= options.count; index += 1) {
    options.signal.throwIfAborted()
    await options.checkpoint()
    options.signal.throwIfAborted()
    const file = await options.convert(index)
    // 转换进行中取消时，丢弃当前未交付的文件，保留之前已交付的结果。
    options.signal.throwIfAborted()
    options.onComplete(index, file)
  }
}

/** 按列表顺序打包 PDF；复用已有 JSZip，分块收集输出以避免额外拼接整包数组。 */
export async function createPdfBatchZip(
  files                                ,
  signal             ,
  onProgress                              ,)                {
  const totalBytes = files.reduce((sum, file) => sum + file.blob.size, 0)
  const reserveBytes = 32 * 1024 * 1024
  /** 打包只检查堆余量，缓存已满时仍允许下载；为后续读取或生成 ZIP 预留空间。 */
  function checkMemory(requiredBytes = reserveBytes) {
    signal.throwIfAborted()
    const memory = getPdfMemoryStatus(0, requiredBytes)
    // 内存不足时停止打包并保留原 PDF，用户仍可逐份下载及释放缓存。
    if (memory.pauseReason) throw new Error('打包所需内存不足，请先逐份下载并释放部分缓存后重试。')
  }

  checkMemory(totalBytes * 2 + reserveBytes)
  const { default: jsZip } = await import('jszip')
  const zip = new jsZip()
  let unreadBytes = totalBytes
  // 逐份读取缓存，避免同时启动全部文件读取；每次分配前都检查取消及内存。
  for (const file of files) {
    checkMemory(unreadBytes + totalBytes + reserveBytes)
    const content = await file.blob.arrayBuffer()
    signal.throwIfAborted()
    zip.file(file.name, content)
    unreadBytes -= file.blob.size
  }

  return new Promise      ((resolve, reject) => {
    // PDF 已有压缩，STORE 仅封装 ZIP，避免再次压缩占用额外 CPU 和内存。
    const stream = zip.generateInternalStream({ type: 'uint8array', compression: 'STORE', streamFiles: true })
    const chunks             = []
    let finished = false
    /** 取消或失败时暂停数据流并释放本次 ZIP 输出，不影响原始 PDF 缓存。 */
    function fail(error         ) {
      // 数据流结束后的迟到事件不能重复处理结果。
      if (finished) return
      finished = true
      stream.pause()
      chunks.length = 0
      signal.removeEventListener('abort', abort)
      reject(error)
    }
    /** 弹窗关闭或页面卸载时立即停止打包。 */
    function abort() {
      fail(signal.reason)
    }
    /** 每个输出分块检查内存并更新进度，完整 ZIP 交付前最多显示 99%。 */
    stream.on('data', (chunk, metadata) => {
      // 内存超限或取消后不再收集后续数据。
      if (finished) return
      try {
        checkMemory()
        chunks.push(chunk            )
        onProgress(Math.min(99, Math.floor(metadata.percent)))
      } catch (error) {
        fail(error)
      }
    }).on('error', fail).on('end', () => {
      // 已取消的数据流即使收到结束事件也不交付 ZIP。
      if (finished) return
      try {
        checkMemory(totalBytes + reserveBytes)
        const blob = new Blob(chunks, { type: 'application/zip' })
        onProgress(100)
        signal.throwIfAborted()
        finished = true
        signal.removeEventListener('abort', abort)
        chunks.length = 0
        resolve(blob)
      } catch (error) {
        fail(error)
      }
    })
    signal.addEventListener('abort', abort, { once: true })
    // 注册监听期间已取消时直接退出，否则开始异步输出。
    if (signal.aborted) abort()
    else stream.resume()
  })
}
