# 《石油勘探与开发》（中文版）排版规格、Origin 中文避坑与引文范例

## 1. 页面与字体规格明细（单栏投稿默认版）

- **页面**：A4（`21.0 × 29.7 cm`），上 `2.2 cm`、下 `2.1 cm`、左 `1.85 cm`、右 `1.85 cm`，版心宽 `17.30 cm`。
- **双栏切换参数**（仅在用户明确要求双栏排版时启用）：
  - 篇首单栏 → 连续分节符切换 2 栏（栏间距 `0.70 cm` = `397 twips`，单栏宽 `8.30 cm`）→ 宽表/宽图/长公式切 1 栏通栏 → 切回 2 栏；
  - 双栏正文通常取 `10.0 pt`（行距 `1.12`）、一级标题 `12.5 pt`、二级标题 `10.0 pt`、表文 `8.0 pt`、参考文献 `8.0 pt`，控制总页数 ≤ 12 页。
- **单栏默认字体表**：
  - `PED Title CN`：黑体 `20.0 pt` 加粗，居中，≤20 汉字
  - `PED Author CN`：仿宋 `14.0 pt`，居中，中文逗号分隔
  - `PED Affil CN`：宋体 `9.0 pt`，居中，例：`（中国石油大学（北京）石油工程学院，北京 102249）`
  - `PED Abs CN`：仿宋 `9.5 pt`，固定行距 `14.0 pt`，两端对齐，“摘要　”黑体加粗
  - `PED Kw CN`：楷体 `9.5 pt`，中文分号隔开，“关键词　”黑体加粗
  - `PED Meta CN`：宋体 `9.0 pt`，例：`中图分类号：TE243　　　文献标志码：A`
  - `PED Title EN`：Times New Roman `13.0 pt` Bold，居中
  - `PED Author EN`：Times New Roman `9.5 pt`，居中
  - `PED Abs EN`：Times New Roman `9.0 pt`，固定行距 `12.5 pt`，两端对齐
  - `Heading 1`：黑体 `13.5 pt` 加粗，段前 `10 pt`、段后 `4 pt`，左顶格，`keep_with_next=True`
  - `Heading 2`：黑体 `10.5 pt` 加粗，段前 `6 pt`、段后 `2.5 pt`，左顶格，`keep_with_next=True`
  - `Normal`：宋体 + Times New Roman `10.5 pt`，`1.22` 倍行距，首行缩进 `0.74 cm`，两端对齐
  - `PED Cap CN` / `PED Cap EN`：黑体 / Times New Roman `9.0 pt` 加粗，居中
  - `Table Text` / `Table Note`：宋体 + Times New Roman `8.5 pt` / `8.0 pt`
  - `Symbol Text`：宋体 + Times New Roman `9.0 pt`，`1.18` 倍行距
  - `Ref Text`：宋体 + Times New Roman `8.5 pt`，`1.14` 倍行距，悬挂缩进 `0.60 cm`

---

## 2. 三线表边框与单元格边距规范

- **顶线**：`single`, `w:sz="12"`（1.5 pt），颜色 `#1A1A1A`
- **复合表头分组下横线**：`single`, `w:sz="4"`（0.5 pt），仅加在跨列分组表头单元格底部
- **表头底线**：`single`, `w:sz="6"`（0.75 pt）
- **表底线**：`single`, `w:sz="12"`（1.5 pt）
- **竖线与内部行线**：全部 `none`（表内专题分组横条可上下加细线 `4`）
- **单元格边距**：上下 `28–35 dxa`，左右 `45–55 dxa`
- **表头单位**：统一斜线法，如 `磁方位平均绝对误差/(°)`、`噪声标准差/nT`、`覆盖率/%`、`单井平均耗时/ms`

---

## 3. Origin 2027 中文绘图与 PowerShell 5.1 避坑清单

1. **中文 Windows 字体 ID 陷阱**：
   - 在中文 Windows 上，Origin LabTalk 的 `font("SimSun")` 返回 `0`（竖排 `@` 字体），会导致所有中文轴标、图例旋转 90° 且严重重叠！
   - 必须使用系统本地化字体名：**`font("宋体")`**（返回 `435`）、`font("黑体")`（`451`）、`font("微软雅黑")`（`437`）；纯数值刻度轴用 `font("Times New Roman")`（`397`）。
2. **PowerShell 5.1 编码与 BOM 陷阱**：
   - Windows PowerShell 5.1 无 BOM 时按 GBK 解析 `.ps1` 文件，中文会乱码；若重复写入双 UTF-8 BOM（`\xef\xbb\xbf\xef\xbb\xbf`），首行注释会被解析为命令报错。
   - 最佳实践：`.ps1` 保持**单个 UTF-8 BOM**，且把全部中文图题/轴标/图例存入 UTF-8 JSON，在 PowerShell 中用 `Get-Content -LiteralPath ... -Raw -Encoding utf8 | ConvertFrom-Json` 读取。
3. **Origin 原生分组柱状图**：
   - 不要逐列添加再手动偏移；将 X 索引列与各系列 Y 列写入同一工作表，用 `NewDataRange(0, 0, nrows-1, nseries)` 一次性按 `plot_type=203` 添加，再按 `layer.plot=k; set %C -cf color("...");` 设置填充色。
   - 分类横轴刻度用独立双列工作表（`Index=1..N, Label=...`）绑定：`layer.x.label.type=2; layer.x.label.dataset$="D?_B"; layer.x.label.show=1;`。
4. **必须视觉复查**：每幅导出 600 dpi PNG 后必须用读图工具逐幅目检，确认文字方向、图例位置、柱高、轴标与边框零冲突。

---

## 4. 参考文献著录样例（GB/T 7714—2015 + 双语对照）

- **中文期刊（双语同号，次行悬挂对齐）**：
  - `[2] 刘修善. 井眼轨迹不确定性表征方法[J]. 石油勘探与开发, 2019, 46(2): 391-396.`
  - `    LIU Xiushan. Borehole trajectory uncertainty and its characterization[J]. Petroleum Exploration and Development, 2019, 46(2): 391-396.`
- **英文期刊**：
  - `[1] WILLIAMSON H S. Accuracy prediction for directional measurement while drilling[J]. SPE Drilling & Completion, 2000, 15(4): 221-233.`
- **SPE 会议技术报告（《石油勘探与开发》工程范例标 `[R]`）**：
  - `[5] BROOKS A G, GURDEN P A, NOY K A. Practical application of a multiple-survey magnetic correction algorithm[R]. SPE 49060, 1998.`
- **英文专著**：
  - `[20] HUBER P J. Robust statistics[M]. New York: Wiley, 1981.`
- **美国专利**：
  - `[3] RUSSELL M K, RUSSELL A W. Surveying of boreholes: US4163324A[P]. 1979-08-07.`

---

## 5. 篇尾“符号注释”格式样例

- 按拉丁字母（A–Z, a–z）→ 希腊字母顺序成段排列，每项采用 `符号——中文释义，单位；`：
  - `A, A_i——磁方位角、测点磁方位角，rad（图表以 (°) 计）；`
  - `H, h_i——井场水平地磁分量、校正磁场水平投影模，nT；`
  - `\kappa——有符号轴向有效增益，无量纲；`
  - `\bm{\Omega}——扫描窗联合新息协方差矩阵，元素单位依行列为 nT²、nT·rad 或 rad²。`
