import {
  AlignmentType,
  Document,
  TabStopType,
  TabStopPosition,
  Paragraph,
  TextRun,
  Tab,
  Header,
  Footer,
  ImageRun,
  TableCell,
  TableRow,
  Table,
  TableLayoutType,
  VerticalAlign,
  InternalHyperlink,
  Bookmark,
  ExternalHyperlink,
  PageReference,
  HorizontalPositionRelativeFrom,
  HorizontalPositionAlign,
  VerticalPositionRelativeFrom,
  VerticalPositionAlign,
  UnderlineType,
  WidthType,
} from "docx";





export class docxConfig {
  create ({ head, bottom, mainTitle, subtitle, tableCell }) {
    const timePeriod = tableCell.timePeriod
    const dateTimeWork = tableCell.dateTimeWork
    const dateTimeWeekend = tableCell.dateTimeWeekend
    const dateImg = tableCell.dateImg
    // 合并单元格测试数据项
    const createTableMergeData = [
      { label: "单元格 1", value: ['单元格 1-3', '单元格 1-4', '单元格 1-5', '单元格 1-6'] },
      { label: "单元格 2", value: ['单元格 2-3', '单元格 2-4', '单元格 2-5', '单元格 2-6'] },
    ]
    const doc = new Document({
      sections: [
        {
          // 对文档进行全局设置配置
          properties: {},

          headers: { // 设置页眉
            default: new Header({ // 创建页眉
              children: [
                new Paragraph({ // 创建段落
                  children: [
                    new TextRun({ // 创建文本对象
                      text: head.title,
                      // underline: {
                      //   type: UnderlineType.SINGLE, // 设置下划线类型为单线
                      // },
                    })
                  ],
                  alignment: AlignmentType.CENTER, // 设置对齐方式为居中对齐 LEFT 左对齐(默认值) - RIGHT 右对齐
                  spacing: {
                    before: 400, // 上方距离
                  },
                  // indent: {
                  //   left: 400, // 设置距离左边边框的距离
                  // },
                })
              ]
            })
          },

          footers: { // 设置页脚
            default: new Footer({ // 创建页脚
              children: [
                new Paragraph({ // 创建段落
                  children: [
                    new TextRun({ // 创建文本对象
                      text: bottom.title,
                    })
                  ],
                  alignment: AlignmentType.CENTER, // 设置对齐方式为居中对齐 LEFT 左对齐(默认值) - RIGHT 右对齐
                })
              ]
            })
          },
          // 设置内容区域
          children: [
            // 测试模板
            // this.createTableTemplateFoundation(),

            // 合并单元格测试
            // ...this.createTableMerge({ text: createTableMergeData }),
            
            // 超链接测试
            // ...this.createTableLink(), // 锚点链接/超链接
            // this.createTableLinkUrl(), // 锚点指向地区

            // --------------- 分割线 -----------------

            // 主标题
            this.createText({ text: mainTitle.title, font: { size: 32 }, alignment: AlignmentType.CENTER }),
            // 副标题
            this.createText({ text: subtitle.title, font: { size: 21 }, spacing: { before: 150, after: 150 }, alignment: AlignmentType.CENTER }),
            // 创建第一行表格
            this.createTable([1800, 1800, 1800, 1800, 1800], { top: 100, bottom: 100 }, { text: timePeriod }),
            // 创建内容表格
            this.createTableFor([1800, 1800, 1800, 1800, 1800], { top: 100, bottom: 100 }, { text: dateTimeWork }),
            // 创建内容表格
            this.createTableFor([1800, 7200], { top: 100, bottom: 100 }, { text: dateTimeWeekend }),
            // 创建内容表格 -- 图片
            this.createImg({ text: dateImg, spacing: { before: 150 }, alignment: AlignmentType.CENTER })
          ],
        },
      ],
    });
    return doc
  }

  // 示例模板
  // 公共调用创建表格区域 -- 单行表格
  // { new Table配置项 } { new TableRow配置项 } { new Table配置项 } { createText方法传入配置项 } -- 可能写的比较繁琐 -- 实际开发可根据具体需求 -- 因为大部门值其实都是固定的
  createTableTemplate (
    { TableColumnWidths, TableHeight, TableBorders },
    { TableRowCantSplit, TableRowTableHeader },
    { TableCellWidth, TableCellMargins, TableCellBorders, TableCellVerticalAlign, TableCellShading },
    { text, font, spacing, alignment, indent, pageBreakBefore }) {
    // 创建表格项
    return new Table({
      columnWidths: TableColumnWidths || [750, 1000, 3750, 1000, 2500], // 设置表格中各列的宽度 以9000磅（点）为基准  例如：[750, 1000, 3750, 1000, 2500]
      borders: { // 定义表格的边框样式
        top: TableBorders?.top || {
          // style: BorderStyle.DOTTED, // 设置顶部边框样式 -- SINGLE：单实线边框样 -- DASHED：虚线边框样式 -- DOTTED：点线边框样式 -- DOUBLE：双实线边框样式 -- NONE：无边框样式
          color: '000000', // 设置边框颜色为黑色
          // size: 1, // 设置边框大小为1磅
        },
        // bottom  设置表格底部边框的样式，用法与top类似。
        // left：设置表格左侧边框的样式，用法与top类似。
        // right：设置表格右侧边框的样式，用法与top类似。
        // insideHorizontal：设置表格内部水平边框的样式，用法与top类似。
        // insideVertical：设置表格内部垂直边框的样式，用法与top类似。
      },
      rows: [ // 设置表格行数和行对象
        new TableRow({ // 创建表格行
          cantSplit: TableRowCantSplit || true, // 设置是否禁止表格行跨页分割 true（禁止分割）或false（允许分割）
          tableHeader: TableRowTableHeader || false, // 设置是否将表格行视为表格的标题行，默认值为false。如果设置为true，则表格行将被视为表格的标题行，表格标题行通常具有不同的样式。
          children: [
            // 创建表格列
            new TableCell({
              width: TableCellWidth || {
                size: 750, // 设置单元格的宽度 总值一般按9000算
                type: WidthType.DXA // 使用DXA单位来定义表格单元格宽度。
              },

              margins: TableCellMargins || { // 设置单元格的边距
                top: 1000,
                right: 0,
                bottom: 1000,
                left: 0
              },

              shading: TableCellShading || {
                // fill: "FF0000", val: ShadingType.REVERSE_DIAGONAL_STRIPE   // 设置底纹颜色为红色 -- 使用反对角线条纹样式
                // ShadingType.CLEAR：清除底纹，即无底纹。
                // ShadingType.SOLID：实心底纹。
                // ShadingType.HORIZONTAL_STRIPE：水平条纹底纹。
                // ShadingType.VERTICAL_STRIPE：垂直条纹底纹。
                // ShadingType.REVERSE_DIAGONAL_STRIPE：反对角线条纹底纹。
                // ShadingType.DIAGONAL_STRIPE：对角线条纹底纹。
                // ShadingType.DIAGONAL_CROSShatch：对角交叉线底纹。
                // ShadingType.THICK_HORIzONTAL：粗水平线底纹。
                // ShadingType.THICK_VERTICAL：粗垂直线底纹。
              },

              border: TableCellBorders || {
                // top: { color: "000000", space: 1, value: BorderStyle.DOT_DOT_DASH }, // 设置顶部边框为点点虚线样式，底部边框为虚线样式
                // space 配置项：
                // 0：边框与内容紧密相邻，无额外间距。
                // 1：边框与内容之间有一个小间距。
                // 2：边框与内容之间有一个中等间距。
                // 3：边框与内容之间有一个大间距。

                // value 配置项：
                // BorderStyle.NONE：无边框。
                // BorderStyle.SINGLE：单线边框。
                // BorderStyle.THICK：粗线边框。
                // BorderStyle.DOUBLE：双线边框。
                // BorderStyle.DOT：点线边框。
                // BorderStyle.DASH：破折号线边框。
                // BorderStyle.DASH_DOT：破折号和点线边框。
                // BorderStyle.DASH_DOT_DOT：破折号和两个点线边框。
                // BorderStyle.SINGLE_WAVE：单波浪线边框。
                // BorderStyle.DOUBLE_WAVE：双波浪线边框。
                // BorderStyle.DOT_DOT_DASH：两点和破折号边框。
              },

              verticalAlign: TableCellVerticalAlign || VerticalAlign.CENTER, // 设置字在单元格对齐方式 垂直居中
              rowSpan: 3, // 设置跨 2 行 -- 注意：此处用的是跨来描述 -- 代表这个单元格会占据3行 -- 前提是存在3个new TableRow
              columnSpan: 2, // 设置跨 2 列
              children: [
                new Paragraph({ // 创建段落
                  children: [
                    new TextRun({ // 创建文本对象
                      text, // 文本
                      name: font?.name || '宋体', // 字体 （例如："宋体"）
                      size: font?.size || 18, // 字号 （例如：14）-- 注意：以size:18为小五为例子 -- 21五号字 -- 具体使用自己调整
                      color: font?.color || '000000', // 颜色 （例如："000000"）
                      underline: font?.underline, // 下划线（例如："single"）
                      // true：显示未格式化的下划线。
                      // false：不显示下划线。
                      // 'dash'：显示虚线下划线。
                      // 'dashDotDotHeavy'：显示双点虚线下划线。
                      // 'dashLong'：显示长虚线下划线。
                      // 'dashLongHeavy'：显示粗长虚线下划线。
                      // 'dotDash'：显示点虚线下划线。
                      // 'dotted'：显示点下划线。
                      // 'dottedHeavy'：显示粗点下划线。
                      // 'double'：显示双下划线。
                      // 'single'：显示单下划线。
                      // 'thick'：显示粗下划线。
                      // 'wave'：显示波浪线下划线。
                      // 'wavyDouble'：显示双波浪线下划线。
                      // 'wavyHeavy'：显示粗波浪线下划线。
                      // 'words'：只在单词下划线
                      bold: font?.bold || false, // 是否加粗（例如：true）
                      italic: font?.italic || false, // 是否斜体（例如：true）
                      strike: font?.strike || false, // 删除线（例如：true）
                      subscript: font?.subscript || false, // 下标（例如：true）
                      superscript: font?.superscript || false // 上标（例如：true）
                    })
                  ],
                  spacing: spacing || { before: 0 }, // 距其他元素距离
                  alignment, // 对齐方式 左对齐 AlignmentType.LEFFT  居中对齐 AlignmentType.CENTER  右对齐 AlignmentType.RIGHT
                  indent, // 缩进 例如，设置indent: 720可以实现一个1英寸的左缩进。 -- { left: 720 } (左缩进)  right（右缩进）、firstLine（首行缩进）
                  pageBreakBefore // 如果设置为true，则在该段落之前会强制插入一个新页。 -- 如果当前段落为首项则不会生效
                })
              ]
            }),
          ]
        })
      ],
    });
  }

  // ----可能上面的有些复杂 ---- 写个基础版本
  createTableTemplateFoundation () {
    return new Table({ // 创建表格
      columnWidths: [9000], // 每个单元格宽度
      layout: TableLayoutType.FIXED, // 布局方式
      rows: [
        new TableRow({ // 创建表格行
          children: [
            new TableCell({ // 创建单元格
              width: {
                size: 9000, // 单元格宽度
                type: WidthType.DXA // 单元格宽度单位
              },
              verticalAlign: VerticalAlign.CENTER, // 设置字在单元格对齐方式 垂直居中
              margins: { top: 100, bottom: 100 }, // 设置边距 -- 用来撑开单元格
              children: [
                new Paragraph({ // 创建段落
                  children: [
                    new TextRun({ // 创建文本对象
                      text: "测试", // 文本
                      name: '宋体', // 字体 （例如："宋体"）
                      size: 18, // 字号 （例如：14）-- 注意：以size:18为小五为例子 -- 21五号字 -- 具体使用自己调整
                      color: '000000', // 颜色 （例如："000000"）
                      underline: false, // 下划线（例如："single"）
                      bold: false, // 是否加粗（例如：true）
                      italic: false, // 是否斜体（例如：true）
                      strike: false, // 删除线（例如：true）
                      subscript: false, // 下标（例如：true）
                      superscript: false // 上标（例如：true）
                    })
                  ],
                  spacing: { before: 0 }, // 距其他元素距离
                  alignment: AlignmentType.CENTER, // 对齐方式 
                })
              ]
            })
          ]
        })
      ]

    });
  }

  // 合并单元格测试
  createTableMerge ({ text }) {
    // 创建表格项
    return new Table({ // 固定信息示例
      columnWidths: [1800, 1800, 1800, 1800, 1800], // 每个单元格宽度
      layout: TableLayoutType.FIXED,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              children: [this.createText({ text: "单元格 1" })],
              rowSpan: 3, // 设置跨 2 行 -- 注意：此处用的是跨来描述 -- 代表这个单元格会占据3行 -- 前提是存在3个new TableRow
              columnSpan: 2 // 设置跨 2 列
            }),
          ]
        }),
        new TableRow({
          children: [
            new TableCell({
              children: [this.createText({ text: "单元格 3" })]
            }),
            new TableCell({
              children: [this.createText({ text: "单元格 4" })]
            })
          ]
        }),
        new TableRow({
          children: [
            new TableCell({
              children: [this.createText({ text: "单元格 5" })]
            }),
            new TableCell({
              children: [this.createText({ text: "单元格 6" })]
            })
          ]
        })
      ]
    });

    // ---------  分割线  --------------

    // return text.map(x => { // 循环信息示例
    //   return new Table({ 
    //     columnWidths: [1800, 1800, 1800, 1800, 1800], // 每个单元格宽度
    //     layout: TableLayoutType.FIXED,
    //     rows: [
    //       new TableRow({
    //         children: [
    //           new TableCell({
    //             children: [this.createText({ text: x.label })],
    //             rowSpan: x.value.length + 1, // 设置跨 子项长度加自身这行  -- 注意：此处用的是跨来描述 -- 代表这个单元格会占据3行 -- 前提是存在3个new TableRow
    //             // columnSpan: 2 // 设置跨 2 列
    //           }),
    //         ]
    //       }),
    //     ].concat( // 拼接两个数组为一个
    //       x.value.map(v => {
    //         return new TableRow({
    //           children: [
    //             new TableCell({
    //               children: [this.createText({ text: v })]
    //             }),
    //           ]
    //         })
    //       }),
    //     )
    //   });
    // })
  }

  // 超链接测试
  createTableLink () {
    return [
      new Paragraph({ // 内部锚点链接
        children: [
          new InternalHyperlink({
            children: [
              new TextRun({
                text: "内部锚点链接",
                style: "Hyperlink", // 声明类型
              }),
            ],
            anchor: "linkUrl", // 指向目标锚点的标识符
          })
        ],
      }),
      new Paragraph({ // 外部超链接
        children: [
          new ExternalHyperlink({
            children: [
              new TextRun({
                text: "项目地址-超链接",
                style: "Hyperlink", // 声明类型
              }),
            ],
            link: "https://gitee.com/kuxiao-smile/export_docx_vue", // 超链接地址
          }),
        ],
      })

    ]
  }

  // 锚点指定区域
  createTableLinkUrl () {
    // 创建表格项
    return new Table({ // 固定信息示例
      columnWidths: [1800, 1800, 1800, 1800, 1800], // 每个单元格宽度
      layout: TableLayoutType.FIXED,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              children: [
                new Paragraph({ // 创建段落
                  pageBreakBefore: true, // 插入一个新页
                  children: [
                    new Bookmark({ // 创建书签
                      id: "linkUrl", // 声明标识符
                      children: [
                        new TextRun({ // 创建文本对象
                          text: "锚点链接目标文本"
                        })
                      ],
                    }),
                  ],
                }),
              ]
            })
          ]
        }),
      ]
    });
  }

  // 公共创建段落区域
  createText ({ text, font, spacing, alignment, indent, pageBreakBefore }) {
    return new Paragraph({ // 创建段落
      children: [
        new TextRun({ // 创建文本对象
          text, // 文本
          name: font?.name || '宋体', // 字体 （例如："宋体"）
          size: font?.size || 18, // 字号 （例如：14）-- 注意：以size:18为小五为例子 -- 21五号字 -- 具体使用自己调整
          color: font?.color || '000000', // 颜色 （例如："000000"）
          underline: font?.underline, // 下划线（例如："single"）
          bold: font?.bold || false, // 是否加粗（例如：true）
          italic: font?.italic || false, // 是否斜体（例如：true）
          strike: font?.strike || false, // 删除线（例如：true）
          subscript: font?.subscript || false, // 下标（例如：true）
          superscript: font?.superscript || false // 上标（例如：true）
        })
      ],
      spacing: spacing || { before: 0 }, // 距其他元素距离
      alignment: alignment || AlignmentType.CENTER, // 对齐方式 左对齐 AlignmentType.LEFFT  居中对齐 AlignmentType.CENTER  右对齐 AlignmentType.RIGHT
      indent, // 缩进 例如，设置indent: 720可以实现一个1英寸的左缩进。 -- { left: 720 } (左缩进)  right（右缩进）、firstLine（首行缩进）
      pageBreakBefore // 如果设置为true，则在该段落之前会强制插入一个新页。 -- 如果当前段落为首项则不会生效
    });
  }

  // 公共创建图片
  createImg ({ text, spacing, alignment }) {
    return new Paragraph({ // 创建段落
      children: [
        new ImageRun({
          data: 'data:image/jpeg;base64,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ACiiigAooooAKKKKACiiigAoo70d6QxewqW1QOzVCx4FWdP5LVcSJ/CaqDCCn80g4AFLW0dEcPUDRR1oNUIqXS5QmsYZ841uzL+7NYZ4nYe/9awmdVJ6DjxRQwpelZnTa4lFFFMQUUUUCCiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiimUFFFFABRRRQAUUUUAFFFFIQUUUUAFFFFABRRRQAUv8JpKXtUiGnkCrunj73+fWqY7VesOrVcDKp8JqCigdKK3OQKQ0tIaoRBdHETGsRhmRz65rXvWxA1ZJHJrGZ10kLRQOg+lFYnQJRRRVAFFFFAmFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFMYUUUUAFFFFABRRRQAUUUUhBRRRQAUUUUAFFFFABS96KT+IVIhDxWnpw4J9hWY/etawGE/AVtAxq7F2iiitjlCkNLSGgRRvz+5as0coKv3zfumFZ6/cFc8zsp7AaKD1pKzNxaKKKoAooooEwooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooopjCiiigAooopAFFFFABRRRQAUUUUAFFFFABRRRQAvej6UcUoxigQx87a17MYiX/dFZDdPxrZtRiFf90VrAwq7FqiiitTlCkpaSkBl3x+9/n0qkDwKt355Yf57VTHQVhM7Kewp60lKaKzNgoooqgCiiigTCiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiimMKKKKACiiikAUUUUAFFFFABRRRQAUUEgUZFABQQRSgE9BUi28spHFMzdSxDhvalAfsBWjFYMPvbTVlbZBj5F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t5APct975u1AFnNFJS4oEFFFFAC0UUUCCg0UUxFmyuSj5PIYgcVtowZcj6c1zaja4/hxzxWxp0+9CDzzkZqrnJVhrcuUUdTRQYiUUUVRIUUUUAFFFFABRRRQIKKKKACiiimMKKKKACiiikAbaOBSZJqWGBpaFG4nJLcjz6DNSJBJJ0Wr0VgoxvGatpCij5VrTkMZVUtjPi08nl8/gatxWiJ0U/nVgAClFUomDm2NEQHanDA7UZoxVGYUUUUAFFFFAC0UUVQgooopDEooooGFFFFABRRRQAtFFFABRRRQAUUUUAFFFFACUEZoopAcv4js+fNA5LjP93oawgcgjunFdtqdqJ4QvUZzXG3EXkXUq9ncgfnXPPc9TCTvGxH1opaSsT0AooooGFFFFABRRRQAUUUUAFFFFABS0lLTQIKO9FFMYkyb154+lUzEYWyOQPWr4Pao5VDDGOtIBkThxjv1qXOPxquE8k5HHaph84z6UCHUUYxRQAUUUUAFFFFMBPTFWrGTZcJGOh3H9Kq+vqKerbCr9xxQZTVzoY2DsfSgHDNVeyffbK/r/jVg/Lj3qjjn7rCiiiqICiiigAooooAKKKKACiiigAooopiCiilCk8YoAaSSOKlih8wgZxVuCwXaCd4NX40CACqUDCdV9CrFYKvPysPpVlIY06KAfYVIKMc5rVKxzSk2FFFFMAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigBaKKKACiiigAooooAKKKKAEooooAawzXIeILQpOjoduSxbj/drscVVuYBJ6/hWc43NqNTklc4VWzGWxSAhjyOlST2xt5sEOM8/NxTMgjpXK0e5CakroSiiikWFFFFABRRRQAUUUUAFFFFABS0lLQgQUUUVQwPHTj60Z/H6UUAcelAhpXd705eBjpRR05pAFFFFABRRRQAUUUUwFooooJNTTWzCE/H9aunoazdKb58e39a0yPlNOJxVFqA6UUDpRVmQUUUUAFFFFABRRRQAUUUUABP1ozkYFEYMhGM/jWhb2YwCwU1RE6kUVobV3OSvH1rTht1jHIwakSNVAAA/Cn44q+Q5ZVG9gFLRRWhkFFFFMYUUUUgCiiigAooooAKKKKACiiigAooooAKKKKACiiigBKKKKACloooASiiigApaKKACiiigAooooASiiigApGGQaWikSc3rtn5kbPGmcKFzn3rnz8hKt8pHGK7+4iWWMqVB+tcjrFl5Fy0hCKrFRgf7v/wBasakT08LW15WZ1FFFYHpXCkpaKBiUUuKMUhiUUuKMUAJRS4ooAKKKKYBRRRQMKKKKBBRRRQAUUUUAFFFFABRRRTAKKKKCWaOmL8271B/9CrS6CqWnri2Ru/8A9lV1ui+9UjiqvUKKKKoyCiiigAooooAKKKKACiiigDXtrYRjrn8Ks0DpSgV08up5rd2HWjFGKXNMAooopAFFFFMAooopDCiiigAooooAKKKKACiiigAooooAKKKKACiiigBKWiigAooooASloooAKKKKACiiigAoooFACUUUUEi0UUUAJ0qrd23nqvsc1a7UnQdKUldFJtO5w+pafLBOw+cqWPOyqZbP8q7m7skulUOxGOmK5G70y4sjtCZQrlmLcrWEoHq4bEc2kirRSDpS4rE9L3QooooJCiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKADNSwIZplCr/e6fSoRwVXu3Fbmh6cxAlfPEh7+1XGNznrVFFDraLZEqNx9frUvRiBV26tjtyg5zjmqrrgc8HOKq1ji5+fUbRRRQMKKKKACiiigAooooAKKKKAOiFFFFdR5oUUUUAFFFFABRRRQAUUUUhhRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFLSUtAgpKWkoAKKKKBBRRRQAUlLSUDAg44qld2kdwpDryRjOavdKbjikyoyad0cdqGkSW5eRdgjHbOTWY0jrxnpxxXfyQRyAh4w2fUVh32hK/KMifNnhKwlA9GhiukjnQM59qQGlmT7OB+837vbbSREEmsWmj0IyjJ6C0UEjJooLCiiigAooooAKKKKACiiigAooooAKKKKACijNA56UAFDN0+lI38WOtWrOx+2kDzfLGN/wDL/a96aVzOdSMFqP0yza8nBkAKo6/L0/z92uvtbRLddqDAz2qOzsYoMkIgz6Jtq90rphCyPGr1nN6DJEDDpms65tc5K/lWn060x0Vu1U43MIzcTAOVIpasXsJictnjbn9aqr2rB6HdGXMh1FFFBQUUUUAFFFFABRRRQB0VFLRXUeaJRS0UAJRRRQAUUUUAFFFFIYUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABS0lLQIKKKKAEopaSgAooooEFFFFAwpaKKAG0hAPXmlooAp3VnHcgjLD6cVh3XhxclovNJ92FdPgDqaCM+mKlxubQrShscNLpl1bk5hIT+8zCq+zA54rup7SGZfmTOfeqEuhWz9Ih+LGsXDsdsMZp7xySk9uaOSfmwPpW5P4clBPkmJfqxqhLpNzCDuKN9P/ANmpcGjqjiYMp0U82ko7J/n/AIDTSMdamxrGonsNooozipNLi4oxTPMo35oIuOopKXGelArhik3CjyZD/wAtKlh0+aXnKfr/AIUWH7SK3IsbqkjjlmAWLnPHpWjBoc0oALRfma2rbR7eDH7oZBzkE1rGnc5KmJinYyLHQnYxtMrr64YGujt7VYFUAE4GOamSNUxgVJWyjY82pVc2FLSUVoZC0UUUEkE8QdCM1kTRGNyO3QE/St0jNUbuDzF6d6ymrm9KbTsZg6UUpGCR6UlZHZcKKKKACiiigAooooA6Oiiiuk80KKKKAEooooAWiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigBKKKKAEoxRRQAgGKXFFLQAm0UxokI5UGpKKB3KTWFux5gi/74FRPo9s3SOIf8ArSpKXKilOS2ZknQrf0j/79imnQYT/zz/79itjFGBS5UV7afcxv+Eeh7eX/AN+hQPD8I/55/wDfoVs/jRinZB7afcyBoMHpH/37FOGhwekf/fsVq80c0WQe2n3M+PSbdP8AljH/AN8VOtjbr/ywj/75qx81Lg+v607Ilzk92MWFF+6gH4U7AHelxRTIuFFFFIBaKKKYwooooEFRyJkVJRSY07GHdR+W+fU1COa076HcBgVljjNYNanZCV0LRRRUmoUUUUAFFFFAHR0UUV0nmhRRRQAlFFFAC0UUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAJRRRQAUUUUAFFFFABRRRQAcUUmKWmAUUUYoASlopaAEozS0lABRRRQAUUUUAFFFFABRRRQAUUUUDCiiigRHIu6sORNrV0FY97Ftc46df51nPY2ovWxVopB0payOsKKKKQ0FFFFAHR0UUV0nmhRRRQAlFFFAC0UUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAJRRRQAUUUUAFFFFABRRRQAUUUUAFFFFAC0UUUwCiiigAooooAKKKKACiiigAooooASiiigAooooAO9Z98nGf9mtDvVa7TMbH/AGTUy2Ki9TFHFOFMfhsU8dKwZ3x1iJRRRSGgooooA6Oiiiuk80KKKKAEooooAWiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooopgFFFFABRRRQAUUUUAFFFFABRRRQAlFLSUAFFFFABUM3+rb6Gpqim+430NA0Ycw/0k/wCe1J3xUswxcPUI+8a5ZbndD4RaKKKZaCiiikB//9kg1KMKIOB6Kw==',
          transformation: {
            width: 100,
            height: 100,
          },
          alignment: AlignmentType.CENTER,
          // floating: {
          //   zIndex: 5,
          //   // 水平定位
          //   horizontalPosition: {
          //     relative: HorizontalPositionRelativeFrom.MARGIN,
          //     align: HorizontalPositionAlign.CENTER
          //   },
          //   // // 垂直定位
          //   verticalPosition: {
          //     relative: HorizontalPositionRelativeFrom.MARGIN,
          //     align: HorizontalPositionAlign.CENTER
          //   }
          // }
        }),
      ],
      spacing,
      alignment: alignment || AlignmentType.CENTER
    });
  }

  // 公共调用创建表格区域 -- 单行表格
  // { new Table配置项 } { new TableRow配置项 } { new Table配置项 } { createText方法传入配置项 } -- 可能写的比较繁琐 -- 实际开发可根据具体需求 -- 因为大部门值其实都是固定的
  createTable (
    columnWidths,
    margins,
    { text, font, spacing, alignment, indent, pageBreakBefore }) {
    // 创建表格项
    return new Table({
      columnWidths: columnWidths || [1800, 1800, 1800, 1800, 1800], // 每个单元格宽度
      layout: TableLayoutType.FIXED,
      rows: text.map(x => {
        return new TableRow({
          children: x.map((v, childIndex) => {
            return new TableCell({
              shading: {
                fill: "ddebf7"
              },
              width: {
                size: columnWidths ? columnWidths[childIndex] : 1000,
                type: WidthType.DXA
              },
              verticalAlign: VerticalAlign.CENTER, // 设置字在单元格对齐方式 垂直居中
              margins: margins || { top: 100, bottom: 100 }, // 设置边距 -- 用来撑开单元格
              children: [
                this.createText({ text: v })
              ]
            })
          })
        })
      })
    });
  }

  // 公共调用创建表格区域 -- 循环生成多行表格 -- 不再写各个属性配置项 -- 有需要看 createTable 公共方法  有具体描述
  createTableFor (
    columnWidths,
    margins,
    { text, font, spacing, alignment, indent, pageBreakBefore }) {
    // 创建表格项
    return new Table({
      columnWidths: columnWidths || [1800, 1800, 1800, 1800, 1800], // 每个单元格宽度
      layout: TableLayoutType.FIXED,
      rows: text.map((x, index) => {
        return new TableRow({ // 列
          children: x.map((v, childIndex) => {
            // 如果不为数组，将其转换为数组
            if (typeof (v) !== 'object') v = [v]
            // 匹配\n换行符号，将其组成['','']此格式
            v.forEach((item, index) => {
              v = item.split('\n');
            })
            return new TableCell({ // 行
              width: {
                size: columnWidths ? columnWidths[childIndex] : 1000,
                type: WidthType.DXA
              },
              verticalAlign: VerticalAlign.CENTER, // 设置字在单元格对齐方式 垂直居中
              margins: margins || { top: 100, bottom: 100 }, // 设置边距 -- 用来撑开单元格
              children: v.map(ite => { // 针对\n 换行符，将其每一段输出成一个段落 -- 以实现换行效果
                return this.createText({ text: ite })
              })
            })
          })
        })
      })
    });
  }
}