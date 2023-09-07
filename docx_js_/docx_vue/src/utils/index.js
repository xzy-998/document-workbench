// 下载文件流  
export const downloadFile = (res, val) => {
  const blob = new Blob([res], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" // for .docx files
  }) // for .xlsx files

  // 通过URL.createObjectURL生成文件路径
  const url = window.URL.createObjectURL(blob)

  // 创建a标签
  const ele = document.createElement("a")
  ele.style.display = "none"
  ele.download = val ? val : '模板'
  // 设置href属性为文件路径，download属性可以设置文件名称
  ele.href = url
  // 将a标签添加到页面并模拟点击
  document.querySelectorAll("body")[0].appendChild(ele)
  ele.click()

  // 移除a标签
  ele.remove()
}