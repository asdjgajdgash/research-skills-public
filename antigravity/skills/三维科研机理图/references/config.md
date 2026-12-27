# 坐标登记和 PowerPoint 叠加配置

两个入口均使用 Python 3.12。坐标登记只依赖 Pillow。叠加脚本需要 Windows、桌面 PowerPoint、Pillow、pywin32、lxml。脚本与项目配置分开存放。输出用新文件名或新目录。

## 运行

~~~powershell
uv run --python 3.12 --with pillow python -B <技能目录>/scripts/register_anchors.py scene.json anchors.json
uv run --python 3.12 --with pillow --with pywin32 --with lxml python -B <技能目录>/scripts/build_figure_ppt.py overlay.json figure.pptx figure.png
~~~

路径有空格时加引号。相对路径从声明它的 JSON 文件解析。可以把所需 PNG 和 JSON 放在一个目录移交。背景替换后重新登记，脚本会核对 SHA-256 和像素尺寸。

## 坐标登记

~~~json
{
  "version": 1,
  "background": "base.png",
  "canvas": {"width": 1200, "height": 700, "width_in": 6.5, "dpi": 600},
  "views": {
    "left": {"origin": [300, 250], "scale": 80, "azimuth_deg": 28, "altitude_deg": 26}
  },
  "anchors": {
    "origin": {"xy": [300, 250]},
    "endpoint": {"view": "left", "xyz": [2, 0, 1]}
  }
}
~~~

画布坐标从左上开始，x 向右、y 向下。宽高定义布局比例，印刷宽度和 dpi 定义输出像素宽度。底图须与画布比例一致。使用脚本自己的正交渲染时同步传入相机原点、投影比例、方位角和仰角。已有位图或其他投影可直接提供二维坐标。锚点可以用于几何核心的位置，也可以用于跨分图对齐。

## PPT 标注

~~~json
{
  "version": 1,
  "registration": "anchors.json",
  "title": "某论文机理图",
  "items": [
    {
      "kind": "group", "name": "左栏",
      "items": [
        {
          "kind": "line", "name": "指向端点", "start": [420, 120],
          "end": {"anchor": "endpoint", "offset": [0, 0]},
          "arrow": "end", "color": "315F91", "width": 1.3
        },
        {
          "kind": "text", "name": "变量标注", "at": [425, 103], "wh": [110, 28],
          "size": 19, "runs": [{"text": "端点 "}, {"text": "x", "italic": true},
                               {"text": "end", "baseline": "sub"}]
        }
      ]
    }
  ]
}
~~~

- "at"、"start"、"end" 可为二维坐标或锚点对象。锚点对象可加画布单位偏移。形状按数组顺序叠放。
- "text" 可用单行纯 "text" 或分段 "runs"。支持 "left"、"center"、"right" 对齐。分段可另设颜色、粗体、斜体及上下标。字体可通过全局 "fonts": {"latin": "Times New Roman", "chinese": "SimSun"} 覆盖。
- "rect" 和 "ellipse" 使用 "at"、"wh"、"fill"、"edge" 和 "edge_pt"。色值为六位 RGB。字号和线条宽度默认用画布单位，"edge_pt" 用印刷磅值。
- "line" 支持 "arrow" 为 "none"、"start"、"end" 或 "both"，可用 "dash": true 设虚线。多段引线由相邻直线组合。
- "group" 至少包含两个对象，可嵌套。输出另有一个容纳底图及标注的总组合。
- 结构式可在某个文本项加 "omml" 字段，值为带命名空间的完整 "m:oMath" 或 "m:oMathPara" XML。保留普通文本或 runs 作为回退。脚本透传结构式并检查 PowerPoint 保存后仍存在。具体字形与版面应在目标 Office 实测，特别是非 Cambria Math 字体的结构式。Microsoft 文档：[Office Math in DrawingML](https://learn.microsoft.com/openspecs/office_standards/ms-odrawxml/38b13e1f-1102-4bb7-819a-dd5d9abdb176)。

