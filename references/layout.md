# 按测量值生成 PowerPoint 草稿

将坐标记录为原图像素。以下为 **通用示例**，不预设用户的用词、颜色、步骤数或场景。把页面标注保存为 UTF-8 编码的 `plan.json`。

```json
{
  "canvas": [1280, 720],
  "font": "Microsoft YaHei",
  "pages": [{
    "size": [1920, 1080],
    "background": "#FFFFFF",
    "items": [
      {"kind":"text","id":"标题","box":[86,104,1480,85],"text":"到场核验流程","fontPx":57.6,"bold":true,"color":"#09274A"},
      {"kind":"node","id":"核验","box":[516,385,295,94],"text":"核验预约","fontPx":28.8,"bold":true,"fill":"#EDF4FD"},
      {"kind":"node","id":"放行","box":[848,385,295,94],"text":"核验后放行","fontPx":28.8,"bold":true,"fill":"#EDF4FD"},
      {"kind":"link","id":"核验到放行","from":"核验","to":"放行","tail":"stealth","color":"#1066BA"}
    ]
  }]
}
```

## 字段约定

- `canvas` 为 96 dpi 下的目标画布，整份文件共用。每页的 `size` 是去掉外框后参考图片的宽、高。选择幻灯片边界后，所有测量坐标都以该边界左上角为原点。
- 对象按从后到前的顺序放入 `items`。同页 `id` 不重复，建议用能在选择窗格识别的名称。除连接线外一律使用 `box: [x,y,宽,高]`。不允许超出源图。
- `kind` 只接受 `text`、`node`、`photo`、`rule`、`link` 五种。表格、图表、母版等不在其中，写入清单会让重建脚本报 `unsupported kind` 中止，必须按下一段改用演示文稿工具的原生接口，不要自造 `kind` 名称。
- 每个 `text` 和 `node` 都必须带 `text` 和 `fontPx`；缺字段时脚本报 `invalid text/font` 中止，审计脚本会报 `Cannot audit package: 'text'`。清单字段不全时补齐清单，不要改脚本或删字段绕过。
- `text` 为文本框。用 `text` 和 `fontPx` 提供文字及源图中的估计字号。可设 `font`、`color`、`bold`、`align`、`valign`、`wrap`、`pad`。内边距顺序为左、上、右、下。默认垂直居中，关闭自动缩字和自动折行，用 `\n` 显式换行。
- `node` 将文字放在可编辑的流程形状中，默认矩形、水平居中。可设 `geometry`、`fill`、`stroke`、`strokePx`。需要给横幅加文字时直接设置左对齐和内边距。
- `rule` 仅用于还原原有分隔线、色条等版式元素，需提供 `fill`。
- `link` 使用 `from` 和 `to` 指向本页文字框或节点的 ID。默认直连右侧至左侧，可将 `route` 设为 `elbow`，将 `fromSide`、`toSide` 设为 `bottom` 和 `top`。默认起点 `head` 无箭头，终点 `tail` 使用 `stealth`。可设 `strokePx`、`color`。连接线在节点后创建，逐条检查是否遮字。
- `photo` 必须来自当前任务获准使用的图片。独立图片使用 `file`。从整页提取照片时，在该页设置 `"source":"input.webp"`，对象中设置 `"crop":[86,282,386,286]`，不再指定 `file`。裁剪坐标为原始整数像素，`box` 为显示位置。文件路径相对清单目录。默认 `fit` 为 `contain`，需要填满照片框时用 `cover` 并确认主体未被裁掉。可用 `alt` 描述照片。
- 表格、图表、混排文字、母版和复杂组合需调用当前演示文稿工具相应的原生接口。不要用脚本不支持的类型冒充完整转换。

## 执行与复核

在可生成本地 PPTX 时，使用支持 `@oai/artifact-tool` 的 Node.js 运行环境，提取图片需要 `sharp`，审计只需 Python 3 标准库。若使用捆绑运行环境，将 `RUNTIME_NODE_MODULES` 指向其依赖目录。若导入报错（模块不存在），先检查 `RUNTIME_NODE_MODULES` 是否指向正确的依赖目录；仍不可用时整体降级，不再尝试修复脚本。用脚本的绝对路径或在技能目录运行以下命令，将输入与草稿放在任务工作区。

```sh
node scripts/rebuild.mjs /path/to/plan.json /path/to/draft.pptx
python scripts/audit.py /path/to/draft.pptx --plan /path/to/plan.json
```

降级执行时（用 python-pptx 等本机库按 plan.json 重建），保持与脚本同等的字段语义：`fill`、`stroke`、`strokePx` 写入形状，`link` 用真正的连接线并吸附到端点对象，字号按 `fontPx × s × 0.75` 换算成磅，照片从原图裁剪后独立插入。降级产物同样用 `audit.py` 检查。

用本机库新建形状时会附带主题样式，渲染后出现原图没有的投影和描边。每个新建形状都要显式清掉主题样式：删除形状的 `p:style` 节点，并写入空的 `<a:effectLst/>`；表格不要用带主题的表样式，改为逐单元格写边框和填充。连接线的端点元素要放在 `p:cNvCxnSpPr` 下才是真吸附，放在 `p:spPr` 里无效且不合规。

`audit.py` 在存在 `errors` 时以退出码 1 结束，可直接用于流水线判断；`review` 项不计入退出码。`--canvas` 接收 96 dpi 像素（如 `--canvas 1280 720`），不是厘米或 EMU。

每次选新文件名，避免覆盖原稿。脚本会生成每页草稿预览。在线编辑时，如会话支持加载模块，可在已连接的空白演示文稿中调用导出的 `await addPages(presentation, plan, assetDirectory)`。它会追加页面，先确认演示文稿的尺寸和已有页数。不要对同一份文稿重复追加。

只检查已有成品时省略 `--plan`。默认检查宽屏，其他尺寸加 `--canvas 宽度 高度`（填 96dpi 像素）。审计报告中 `errors` 为需要修复的差异，`review` 为需要人工核对的图像或连接情况。清单检查适用于此脚本生成的对象。自定义表格、图表或母版需单独核验。自动检查不判断 OCR 是否忠实于原文、替换图片是否合适、字距是否一致或连接线是否遮挡，仍要重新渲染并对照原图。

## 不要这样做

- 不要把源图的右边界当成 `box` 的宽度。`box` 是 `[左, 上, 宽, 高]`，宽度要由右边界减左边界得出。
- 不要把草稿、预览图、清单等产物写进技能目录，产物和构建脚本都放在任务工作区。
- 不要把同一字族下的不同字重合并成同一个字体，原图标题粗、正文轻就分别指定字重。
- 不要用脚本驱动本机 PowerPoint 等办公软件做无头渲染，系统权限拦截时还会误唤起默认程序。
