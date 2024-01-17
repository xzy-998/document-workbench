# 1 docx_vue -- 导出DOCX文件前端服务

![效果图](../../%E6%95%88%E6%9E%9C%E5%9B%BE.png)

### 1.1 下载所需包

```
npm i
```

### 1.2 启动命令
需先启动 平级目录下的 `node_server` node服务
```
npm run serve
```

### 1.3 主要文件描述

```
vue.config.js      打包配置文件 -- 包含接口代理 -- 如需要在此处修改
@/api/docx.js      定义接口配置文件
@/utils/docx.js    生成docx.js配置文件
@/utils/index.js   公共方法文件
@/utils/request.js 请求配置接口
@/views/docx.vue   导出docx文件
// --- 省略不相关文件描述 ---
```

# 2 注意事项

![问题描述](./src/assets/c1e5a69f88ddabb22dee4460ad99d15.png)

### 2.1 说明
如果使用DOCX.JS导出下载的文件用 Microsoft Word 打开碰到了这个问题（WPS打开不会有这个问题），那么需要检查生成文件的配置代码了，基本可以断定是文件内部的样式出现了问题，或者是出现了不规范的代码（虽然正常导出了，并且用WPS能打开），如需体验点击页面上  下载DOCX - 错误  按钮

```javascript
alignment: AlignmentType.CENTER || verticalAlign: VerticalAlign.CENTER   
// 推荐改成 - 不然也可能会报以上描述的错误
alignment: "center" || verticalAlign: "center"
```

### 2.2 合并单元格跨分页被吞字问题
暂时未发现好的解决办法,建议在被吞字的段落文字上边加一组空段落就解决了

```javascript
new Paragraph({
  children: [
    new TextRun({
      text:''
    })
  ]
})
```







