# 导出 word 模板 需额外安装的 NPM 包

```
// 安装 docxtemplater --- 需 node 版本 >= 14

npm install docxtemplater pizzip --save

// 安装 jszip-utils

npm install jszip-utils --save

// 安装 jszip

npm install jszip --save

// 安装 FileSaver

npm install file-saver --save

// 安装 angular-expressions

npm install angular-expressions --save

// 安装 image-size

npm install image-size --save

// 图片模块，没有图片需求可以不装

npm install docxtemplater-image-module-free
```

# 替换字符示例 (不要用驼峰命名,字符替换会不生效)

## 单字符模板字符替换

```
name: "", // 示例

{name}
```

## 文本框

```
textarea:"", // 示例

{#textarea}

{.}

{/textarea}

```

## 数组-对象

```
[{ name: "测试", thing: "上班" },] // 示例

{#thinglist}

{name}-{thing}

{/thinglist}
```

## 图片

```
imglist: [
{imgUrl: "file/微信图片_20220209193410.jpg",},
{imgUrl: "file/1640766512(1).png",},
],

{#imglist}

{%imgUrl}

{/imglist}
```



# 注意

图片宽高被特殊处理过（为了适应A4纸大小），如不希望处理 ，只需把 `home.vue` 里的`92`行处理文本，`getBase64Sync`转换base64格式方法，`exportWord` 导出方法提取处理即可，注意图片宽高接收的是一个二维数组，如果想改，移步`@/utils/exportFile.js`文件`108-118`行，注意`114`行代码（主要改这个）即可。







