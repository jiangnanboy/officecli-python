# OfficeCLI Python

**OfficeCLI Python** 是一个命令行工具，用于创建、读取、修改和查询 Office 文档（`.docx`、`.xlsx`、`.pptx`）。

README：[中文](README.md) | [English](README_EN.md)

## 功能特性

- **多格式支持**：`.docx`（Word）、`.xlsx`（Excel）、`.pptx`（PowerPoint）
- **完整 CRUD 操作**：创建、查看（view/get/query）、修改（set/add/remove/move/swap）、删除
- **文档节点树**：使用 CSS 风格路径选择器导航文档（如 `/slide[1]/shape[2]`）
- **模板合并**：基于 Jinja2 的模板引擎，支持文档批量生成
- **公式引擎**：内置 195+ 个 Excel 公式函数（数学、财务、统计、字符串、逻辑、信息类）
- **MCP 服务器**：Model Context Protocol JSON-RPC 服务器，用于 AI 集成
- **Watch 服务器**：基于 Flask 的实时预览服务器
- **JSON 输出模式**：使用 `--json` 标志输出机器可解析的 JSON 信封
- **属性自动纠正**：基于编辑距离的拼写纠错，自动修正属性名
- **批量操作**：从批处理文件中执行多条命令
- **技能/插件系统**：通过自定义技能和插件进行扩展

## 项目统计

| 指标 | 数值 |
|------|------|
| Python 文件数 | 73 |
| 代码行数 | ~50,000 |
| CLI 命令数 | 29 |
| Word 支持的 add 类型 | 44 |
| Excel 支持的 add 类型 | 34 |
| PPTX 支持的 add 类型 | 23 |
| 公式函数数 | 195+ |
| Word 扩展模块 | 15 个 |
| Excel 扩展模块 | 12 个 |
| PPTX 扩展模块 | 16 个 |

---

## 安装

### 环境要求

- **Python 3.9+**（已测试 3.9、3.10、3.11、3.12、3.13）

### 从源码安装

```bash
# 进入项目目录
cd officecli-python

# 以开发模式安装（可编辑）
pip install -e .
pip install -e . -i https://pypi.tuna.tsinghua.edu.cn/simple --trusted-host pypi.tuna.tsinghua.edu.cn
# 或安装所有可选依赖
pip install -e ".[all]"
```

### 手动安装依赖

```bash
pip install python-docx openpyxl python-pptx lxml Jinja2 click
```

### 可选依赖

```bash
# Watch 服务器（实时预览）
pip install flask

# 开发/测试
pip install pytest pytest-cov
```

### 验证安装

```bash
officecli --version
# 输出：officecli, version 0.1.0

officecli --help
# 显示所有可用命令
```

---

## 快速入门

### 1. 创建文档

```bash
# 创建空白 Word 文档
officecli create report.docx --title "月度报告"

# 创建空白 Excel 工作簿
officecli create data.xlsx --title "销售数据"

# 创建空白 PowerPoint 演示文稿
officecli create slides.pptx --title "Q4 演示" --layout "Title Slide"

# 使用中文区域设置（自动设置宋体等字体）
officecli create report.docx --locale zh-CN

# 创建最小化空白文档（不含默认内容）
officecli create blank.pptx --minimal

# 强制覆盖已有文件
officecli create report.docx --force
```

### 2. 查看文档

```bash
# 纯文本查看
officecli view report.docx text

# 带注释查看（标注元素类型和路径）
officecli view report.docx annotated

# 查看文档大纲/结构
officecli view slides.pptx outline

# 查看文档统计信息（段落数、字符数等）
officecli view report.docx stats

# 查看潜在问题（空元素、断链引用等）
officecli view report.docx issues

# 生成 HTML 预览
officecli view slides.pptx html -o preview.html

# 生成 SVG 概览图（仅 PPTX）
officecli view slides.pptx svg -o overview.svg

# 生成 PDF（需要安装 LibreOffice）
officecli view report.docx pdf -o output.pdf

# 查看表单域 / 模板占位符
officecli view template.docx forms

# 指定行范围查看
officecli view report.docx text --start-line 10 --end-line 50

# Excel 列过滤查看
officecli view data.xlsx text --cols "姓名,金额,日期"

# JSON 输出模式
officecli --json view report.docx stats
```

### 3. 获取元素

```bash
# 获取根元素
officecli get report.docx /

# 获取第一个段落，深度为 2
officecli get report.docx /p[1] --depth 2

# 获取表格中特定单元格
officecli get report.docx /tbl[1]/row[2]/cell[3]

# 获取幻灯片中的形状
officecli get slides.pptx /slide[1]/shape[2] --depth 3

# 获取并保存二进制内容（如嵌入图片）
officecli get report.docx /picture[1] --save image.png
```

### 4. 设置属性

```bash
# 设置段落的加粗和字号
officecli set report.docx /p[1] --prop bold=true --prop font-size=14pt

# 设置文本内容
officecli set report.docx /p[2] --prop text="你好世界"

# 设置字体颜色（十六进制）
officecli set report.docx /p[1] --prop font-color=#FF0000

# 设置对齐方式
officecli set report.docx /p[3] --prop alignment=center

# 查找替换文本
officecli set report.docx / --find "旧文本" --replace "新文本"

# 设置 Excel 单元格值
officecli set data.xlsx /sheet[1]/cell[A1] --prop value="合计"

# 设置列宽
officecli set data.xlsx /sheet[1]/col[A] --prop width=20

# 设置单元格填充颜色
officecli set data.xlsx /sheet[1]/cell[B2] --prop fill-color=FFFF00

# 设置幻灯片背景色
officecli set slides.pptx /slide[1] --prop background-color=4472C4

```

### 5. 添加元素

#### Word 文档

```bash
# 添加段落
officecli add report.docx / --type paragraph --prop text="新段落"

# 添加带格式的段落
officecli add report.docx / --type paragraph \
  --prop text="加粗标题" \
  --prop bold=true \
  --prop font-size=18pt

# 添加表格（3行4列）
officecli add report.docx / --type table --prop rows=3 --prop cols=4

# 向已有表格添加行
officecli add report.docx /tbl[1] --type row --index 2

# 添加图片
officecli add report.docx / --type picture --prop src=logo.png --prop width=200px

# 添加超链接
officecli add report.docx /body/p[1] --type hyperlink \
  --prop url="https://example.com" --prop text="点击这里"

# 添加页眉
officecli add report.docx /section[1] --type header --prop text="报告页眉"

# 添加页脚（含页码）
officecli add report.docx /section[1] --type footer --prop text="第 " --prop page-number=true

# 添加书签
officecli add report.docx /body/p[2] --type bookmark --prop name="第一章"

# 添加批注
officecli add report.docx /body/p[1] --type comment --prop text="请审核此部分"

# 添加水印
officecli add report.docx / --type watermark --prop text="机密"

# 添加目录
officecli add report.docx / --type toc

# 添加脚注
officecli add report.docx /body/p[1] --type footnote --prop text="补充信息"

# 添加分页符
officecli add report.docx /body/p[1] --type pagebreak

# 添加分节符（横向）
officecli add report.docx / --type section --prop orientation=landscape

# 添加图表
officecli add report.docx / --type chart --prop chart-type=bar --prop title="销售图表"

# 添加自定义样式
officecli add report.docx / --type style --prop name="自定义标题" --prop bold=true

# 克隆已有元素
officecli add report.docx / --type paragraph --from /body/p[1]
```

#### Excel 工作簿

```bash
# 添加新工作表
officecli add data.xlsx / --type sheet --prop name="汇总"

# 添加数据行
officecli add data.xlsx /sheet[1] --type row --prop values="张三,100,200"

# 添加命名区域
officecli add data.xlsx /sheet[1] --type namedrange --prop name="总计区域" --prop ref="A1:D10"

officecli add data.xlsx /sheet[1] --type namedrange --prop name="我的发" --prop ref="A1:D10"  

# 添加图表
officecli add data.xlsx /sheet[1] --type chart --prop chart-type=column --prop title="营收"

# 添加数据透视表
officecli add data.xlsx /sheet[1] --type pivot_table \
  --prop source="A1:D100" --prop target="E1"

# 添加数据验证（下拉列表）
officecli add data.xlsx /sheet[1]/cell[A1] --type validation \
  --prop type=list --prop formula1='"是,否,待定"'

# 添加条件格式
officecli add data.xlsx /sheet[1]/range[A1:A10] --type conditional_format \
  --prop condition=greaterThan --prop formula="100" --prop fill-color=FF0000

# 添加自动筛选
officecli add data.xlsx /sheet[1]/range[A1:D10] --type autofilter

# 添加迷你图
officecli add data.xlsx /sheet[1]/range[E1:E10] --type sparkline --prop source="A1:D10"

# 添加切片器
officecli add data.xlsx /sheet[1] --type slicer --prop source="Sheet1!A1:D100"

# 添加排序规则
officecli add data.xlsx /sheet[1] --type sort --prop range="A1:D100" --prop column=1 --prop order=asc

# 添加工作表保护
officecli add data.xlsx /sheet[1] --type protection --prop password="123456"

# 冻结窗格
officecli add data.xlsx /sheet[1] --type freeze --prop row=2 --prop col=3

# 设置打印区域
officecli add data.xlsx /sheet[1] --type print_area --prop area="A1:F50"

```

#### PowerPoint 演示文稿

```bash
# 添加新幻灯片
officecli add slides.pptx / --type slide --prop layout="Title and Content"

# 添加文本框
officecli add slides.pptx /slide[1] --type shape \
  --prop shape-type=textbox --prop text="你好" --prop x=100 --prop y=200

# 添加图片
officecli add slides.pptx /slide[1] --type picture --prop src=image.png

# 添加动画效果
officecli add slides.pptx /slide[1]/shape[1] --type animation \
  --prop effect=fade --prop trigger=onPage

# 添加幻灯片切换效果
officecli add slides.pptx /slide[1] --type transition --prop effect=fade

# 添加演讲者备注
officecli add slides.pptx /slide[1] --type notes --prop text="备注内容"

# 添加连接线
officecli add slides.pptx /slide[1] --type connector \
  --prop start-x=100 --prop start-y=100 --prop end-x=300 --prop end-y=300

# 添加视频（未测）
officecli add slides.pptx /slide[1] --type video --prop src=video.mp4

# 添加音频（未测）
officecli add slides.pptx /slide[1] --type audio --prop src=bgm.mp3

# 添加 3D 模型（未测）
officecli add slides.pptx /slide[1] --type 3dmodel --prop src=model.glb

# 添加表格
officecli add slides.pptx /slide[1] --type table --prop rows=3 --prop cols=4

# 添加公式
officecli add slides.pptx /slide[1] --type equation --prop mathml="<math>...</math>"

# 添加超链接
officecli add slides.pptx /slide[1] --type hyperlink --prop url="https://example.com"

```

### 6. 删除元素

```bash
# 删除段落
officecli remove report.docx /p[3]

# 删除表格行（向上移动）
officecli remove data.xlsx /sheet[1]/row[5] --shift up

# 删除列（向左移动）
officecli remove data.xlsx /sheet[1]/col[C] --shift left

# 删除幻灯片
officecli remove slides.pptx /slide[3]

# 删除形状
officecli remove slides.pptx /slide[1]/shape[2]
```

### 7. 移动和交换

```bash
# 将段落移动到另一个段落之后
officecli move report.docx /p[2] --to / --after /p[5]

# 移动到指定位置
officecli move report.docx /p[1] --to / --index 10

# 在演示文稿中移动幻灯片
officecli move slides.pptx /slide[3] --to / --index 1

# 交换两个元素
officecli swap report.docx /p[1] /p[5]

```

### 8. 查询（CSS 风格选择器）

```bash
# 查找所有段落
officecli query report.docx paragraph

# 查找所有加粗段落
officecli query report.docx "paragraph[bold=true]"

# 查找所有表格
officecli query report.docx table

# 查找所有图片
officecli query report.docx picture

# 查找幻灯片1上所有形状
officecli query slides.pptx "slide[1] > shape"

# 按关键词过滤结果
officecli query report.docx paragraph --find "重要"

# 查找所有超链接
officecli query report.docx hyperlink
注：[]，没找到
```

### 9. 批量操作

```bash
# 从批处理文件执行命令

officecli batch commands.txt

# 批处理文件示例内容：
# create output.docx --title "批量报告"
# add output.docx / --type paragraph --prop text="第一节"
# add output.docx / --type paragraph --prop text="第二节"
```

### 10. 合并文档

```bash
# 合并多个文档
officecli merge report.docx --input appendix.docx --input data.docx

# 使用模板变量合并
officecli merge merged.docx --data '{"name": "张三"}' -o output.docx
没有将内容merge到merged.docx中


```

### 11. 模板合并（Jinja2）

```bash
# 使用 JSON 数据合并模板
officecli merge template.docx --data '{"name": "张三", "date": "2024-01-01"}'
没有将内容merge到template.docx中



# 从文件读取数据并合并
officecli merge template.pptx --data variables.json -o result.pptx
这个没有将variables.json里的内容merge到result.pptx中。


# 模板语法：在文档中使用 {{变量名}} 占位符
```

支持的 Jinja2 特性：
- 条件判断：`{% if condition %}...{% endif %}`
- 循环：`{% for item in items %}{{item.name}}{% endfor %}`
- 过滤器：`{{name | upper}}`

### 12. 导出文档结构

```bash
# 导出为 JSON
officecli dump report.docx

# 指定深度导出
officecli dump report.docx --depth 5

# 导出到文件
officecli dump report.docx -o structure.json
```

### 13. 验证文档

```bash
# 检查结构问题
officecli validate report.docx

# 使用 JSON 输出验证结果
officecli --json validate report.docx
```

### 14. 原始 XML 访问

```bash
# 获取元素的原始 XML
officecli raw report.docx /p[1]

# 设置元素的原始 XML
officecli raw-set report.docx /p[1] --xml "<w:p><w:r><w:t>新内容</w:t></w:r></w:p>"

```

### 15. 导入内容

```bash
# 从其他文件导入内容
officecli import report.docx --from appendix.docx --path /paragraph

# 从 CSV 导入数据到 Excel
officecli import data.xlsx --from data.csv --sheet "Sheet1"
Error: PK cannot be used in worksheets.

```

### 16. 保存和打开

```bash
# 显式保存文档
officecli save report.docx

# 另存为新文件
officecli save report.docx -o report_backup.docx
Error: WordHandler.save() takes 1 positional argument but 2 were given

# 用默认程序打开文档
officecli open report.docx
Error: [WinError -1] Windows Error 0xffffffff: 'E:\\git_project\\officecli-python\\report.docx'

# 关闭文档（释放资源）
officecli close report.docx
```

### 17. Watch 服务器（实时预览）

```bash
# 启动文档的实时预览服务器
officecli watch start report.docx --port 8080

# 停止监控
officecli watch stop report.docx

# 设置自动刷新间隔
officecli watch start slides.pptx --port 9090 --interval 2
```

### 18. MCP 服务器（AI 集成）

```bash
# 启动 MCP JSON-RPC 服务器供 AI Agent 使用
officecli mcp --port 3001

# 标准输入/输出模式（用于管道通信）
officecli mcp --stdio
```

### 19. 技能和插件

```bash
# 列出可用技能
officecli skills

# 加载自定义技能
officecli load_skill my_skill.py

# 列出已安装插件
officecli plugins

# 安装插件
officecli install plugin-name

# 检查更新
officecli update-check
```

---

## 命令参考

| 命令 | 说明 |
|------|------|
| `create` | 创建空白文档（.docx、.xlsx、.pptx） |
| `view` | 查看文档内容（text、annotated、outline、stats、issues、html、svg、pdf、forms） |
| `get` | 获取路径处的元素 |
| `set` | 设置元素属性 |
| `add` | 向文档添加新元素 |
| `remove` | 删除路径处的元素 |
| `move` | 移动元素到新位置 |
| `swap` | 交换两个元素 |
| `query` | CSS 风格的文档元素查询 |
| `batch` | 从批处理文件执行命令 |
| `dump` | 导出文档结构为 JSON |
| `merge` | 合并文档或应用模板 |
| `validate` | 验证文档结构 |
| `raw` | 获取元素的原始 XML |
| `raw-set` | 设置元素的原始 XML |
| `config` | 获取/设置配置 |
| `help` | 显示命令的详细帮助 |
| `import` | 从其他文件导入内容 |
| `save` | 保存当前文档 |
| `open` | 用默认程序打开文档 |
| `close` | 关闭文档句柄 |
| `watch` | 启动/停止实时预览服务器 |
| `skills` | 列出可用技能 |
| `load_skill` | 加载自定义技能 |
| `mcp` | 启动 MCP JSON-RPC 服务器 |
| `refresh` | 刷新内部状态 |
| `plugins` | 列出已安装插件 |
| `install` | 安装插件 |
| `update-check` | 检查可用更新 |
| `add-part` | 添加文档部件/关系 |

### 全局选项

| 选项 | 说明 |
|------|------|
| `--json` | 以 JSON 信封格式输出结果 |
| `--version` | 显示版本信息 |
| `--help` | 显示命令帮助 |

---

## 路径选择器语法

OfficeCLI 使用 CSS 风格的路径选择器来定位文档元素：

```
/                           根元素
/paragraph[1]                第一个段落
/paragraph[last]             最后一个段落
/table[2]/row[3]/cell[1]   第2个表格第3行第1个单元格
/slide[1]/shape[2]          第1张幻灯片第2个形状
/sheet[1]/cell[A1]          第1个工作表的A1单元格
/sheet[1]/range[A1:D10]     单元格范围A1:D10
/section[1]/header          第一个节的页眉
/body/paragraph              body 下的所有段落
/slide > shape              slide 的直接子形状
```

### 支持的 add 元素类型

#### Word（.docx）— 44 种
`paragraph`、`run`、`table`、`row`、`col`、`cell`、`tab`、`ptab`、`chart`、`picture`、`ole`、`comment`、`bookmark`、`hyperlink`、`section`、`footnote`、`endnote`、`toc`、`style`、`header`、`footer`、`pagebreak`、`sdt`、`watermark`、`textbox`、`shape`、`formfield`、`ins`、`del`、`moveto`、`movefrom`、`equation`、`field`、`symbol`、`break`、`numbering`、`indent`、`property`、`modify`、`restore`、`sectpr`、`bookmarkstart`、`bookmarkend`

#### Excel（.xlsx）— 34 种
`sheet`、`row`、`cell`、`namedrange`、`comment`、`validation`、`autofilter`、`conditional_format`、`conditional_format_cell`、`conditional_format_unique`、`conditional_format_duplicate`、`conditional_format_above_average`、`conditional_format_below_average`、`conditional_format_top10`、`conditional_format_bottom10`、`ole`、`picture`、`shape`、`table`、`chart`、`pivot_table`、`slicer`、`col`、`pagebreak`、`rowbreak`、`colbreak`、`sparkline`、`sort`、`protection`、`freeze`、`print_area`、`print_title`、`group`、`outline`

#### PowerPoint（.pptx）— 23 种
`slide`、`shape`、`picture`、`ole`、`chart`、`series`、`table`、`equation`、`notes`、`video`、`connector`、`group`、`placeholder`、`row`、`col`、`cell`、`animation`、`hyperlink`、`paragraph`、`run`、`3dmodel`、`transition`、`audio`

---

## 支持的 set 属性

### 通用属性

| 属性 | 说明 | 示例 |
|------|------|------|
| `text` | 文本内容 | `--prop text="你好"` |
| `bold` | 加粗 | `--prop bold=true` |
| `italic` | 斜体 | `--prop italic=true` |
| `underline` | 下划线 | `--prop underline=true` |
| `strikethrough` | 删除线 | `--prop strikethrough=true` |
| `font-size` | 字号 | `--prop font-size=14pt` |
| `font-name` / `font-family` | 字体族 | `--prop font-name=Arial` |
| `font-color` / `color` | 字体颜色（十六进制） | `--prop font-color=FF0000` |
| `background-color` / `fill-color` | 背景颜色 | `--prop fill-color=FFFF00` |
| `alignment` / `align` | 水平对齐 | `--prop alignment=center` |
| `valign` | 垂直对齐 | `--prop valign=middle` |
| `width` | 元素宽度 | `--prop width=200px` |
| `height` | 元素高度 | `--prop height=100px` |
| `orientation` | 页面方向 | `--prop orientation=landscape` |
| `title` | 标题 | `--prop title="报告标题"` |
| `author` | 作者 | `--prop author="张三"` |
| `subject` | 主题 | `--prop subject="年度报告"` |

### Excel 专用属性

| 属性 | 说明 | 示例 |
|------|------|------|
| `value` | 单元格值 | `--prop value="100"` |
| `number-format` | 数字格式 | `--prop number-format=0.00` |
| `row-height` | 行高 | `--prop row-height=25` |
| `col-width` | 列宽 | `--prop col-width=20` |
| `merge` | 合并单元格 | `--prop merge=true` |
| `wrap` | 自动换行 | `--prop wrap=true` |

---

## 公式引擎

OfficeCLI 内置 Excel 公式引擎，支持 195+ 个函数：

### 函数分类

- **数学函数**：`SUM`、`AVERAGE`、`COUNT`、`MIN`、`MAX`、`ABS`、`ROUND`、`POWER`、`SQRT`、`LOG`、`EXP`、`MOD`、`CEILING`、`FLOOR`、`INT`、`TRUNC`、`SIGN`、`PRODUCT`、`QUOTIENT`、`AGGREGATE`
- **三角函数**：`SIN`、`COS`、`TAN`、`ASIN`、`ACOS`、`ATAN`、`ATAN2`、`RADIANS`、`DEGREES`、`SINH`、`COSH`、`TANH`、`PI`
- **统计函数**：`STDEV`、`STDEVP`、`VAR`、`VARP`、`MEDIAN`、`MODE`、`PERCENTILE`、`QUARTILE`、`RANK`、`LARGE`、`SMALL`、`COUNTIF`、`SUMIF`、`AVERAGEIF`、`COUNTIFS`、`SUMIFS`、`AVERAGEIFS`、`FREQUENCY`、`CORREL`、`FORECAST`、`TREND`、`GROWTH`、`INTERCEPT`、`SLOPE`、`RSQ`、`STEYX`
- **财务函数**：`PMT`、`FV`、`PV`、`NPV`、`IRR`、`NPER`、`RATE`、`DB`、`DDB`、`SLN`、`SYD`、`VDB`、`EFFECT`、`NOMINAL`、`CUMIPMT`、`CUMPRINC`
- **字符串函数**：`CONCATENATE`、`LEFT`、`RIGHT`、`MID`、`LEN`、`UPPER`、`LOWER`、`TRIM`、`SUBSTITUTE`、`REPLACE`、`FIND`、`SEARCH`、`TEXT`、`VALUE`、`REPT`、`EXACT`、`CHAR`、`CODE`、`FIXED`
- **日期/时间函数**：`YEAR`、`MONTH`、`DAY`、`HOUR`、`MINUTE`、`SECOND`、`DATE`、`TIME`、`NOW`、`TODAY`、`DATEDIF`、`WEEKDAY`、`WEEKNUM`、`EDATE`、`EOMONTH`、`YEARFRAC`、`DAYS360`、`NETWORKDAYS`
- **逻辑函数**：`IF`、`AND`、`OR`、`NOT`、`XOR`、`IFERROR`、`IFNA`、`SWITCH`、`IFS`
- **信息函数**：`ISBLANK`、`ISNUMBER`、`ISTEXT`、`ISERROR`、`ISNA`、`ISFORMULA`、`TYPE`、`N`、`NA`
- **查找/引用函数**：`VLOOKUP`、`HLOOKUP`、`INDEX`、`MATCH`、`OFFSET`、`INDIRECT`、`ROW`、`COLUMN`、`ROWS`、`COLUMNS`、`ADDRESS`、`CHOOSE`、`TRANSPOSE`
- **数据库函数**：`DSUM`、`DAVERAGE`、`DCOUNT`、`DCOUNTA`、`DMAX`、`DMIN`

---

## 项目结构

```
officecli-python/
├── pyproject.toml                  # 项目元数据和依赖配置
├── README.md                       # 本文件
├── requirements.txt                # 依赖清单
├── officecli/
│   ├── __init__.py                 # 包初始化，版本号
│   ├── __main__.py                 # python -m officecli 入口
│   ├── commands/                   # 命令模块
│   │   ├── cli.py                  # 主 CLI（29 个命令）
│   │   ├── builtin_help.py         # 内置帮助系统
│   │   ├── install.py              # 插件安装
│   │   ├── plugins.py              # 插件管理
│   │   ├── refresh.py              # 状态刷新
│   │   ├── resident.py             # 常驻模式（长运行）
│   │   └── update_checker.py       # 版本更新检查
│   ├── core/                       # 核心引擎
│   │   ├── document_handler.py     # 基础处理器接口（IDocumentHandler）
│   │   ├── document_node.py        # 文档树节点模型
│   │   ├── exceptions.py           # 自定义异常
│   │   ├── formula_evaluator.py    # Excel 公式引擎（195+ 函数）
│   │   ├── mcp_server.py           # MCP JSON-RPC 服务器
│   │   ├── output_formatter.py     # JSON/文本输出格式化
│   │   ├── parse_helpers.py        # 属性/位置解析工具
│   │   ├── template_merger.py      # Jinja2 模板合并
│   │   ├── units.py                # EMU/PT/CM 单位转换
│   │   └── watch_server.py         # Flask 实时预览服务器
│   └── handlers/                   # 文档处理器
│       ├── word_handler.py         # Word (.docx) 处理器
│       ├── excel_handler.py        # Excel (.xlsx) 处理器
│       ├── pptx_handler.py         # PowerPoint (.pptx) 处理器
│       ├── word_extensions/        # Word 扩展模块（15 个）
│       │   ├── bookmarks.py        # 书签管理
│       │   ├── comments.py         # 批注管理
│       │   ├── equations.py        # 公式插入
│       │   ├── fields.py           # Word 域代码
│       │   ├── footnotes.py        # 脚注/尾注管理
│       │   ├── form_fields.py      # 表单域处理
│       │   ├── headers_footers.py  # 页眉/页脚管理
│       │   ├── hyperlinks.py       # 超链接管理
│       │   ├── i18n.py             # 国际化支持
│       │   ├── images.py           # 图片插入
│       │   ├── sdt.py              # 结构化文档标签
│       │   ├── sections.py         # 节/页面设置
│       │   ├── styles.py           # 样式管理
│       │   ├── toc.py              # 目录
│       │   └── watermark.py        # 水印
│       ├── excel_extensions/        # Excel 扩展模块（12 个）
│       │   ├── autofilter.py       # 自动筛选
│       │   ├── conditional_format.py # 条件格式
│       │   ├── images.py           # 图片插入
│       │   ├── named_ranges.py     # 命名区域
│       │   ├── pivot_table.py      # 数据透视表
│       │   ├── print_settings.py   # 打印区域/标题
│       │   ├── protection.py       # 工作表/工作簿保护
│       │   ├── shapes.py           # 形状管理
│       │   ├── slicer.py           # 切片器
│       │   ├── sort.py             # 数据排序
│       │   ├── sparklines.py       # 迷你图
│       │   └── validation.py       # 数据验证
│       └── pptx_extensions/         # PPTX 扩展模块（16 个）
│           ├── animations.py       # 动画效果
│           ├── comments_rtl.py     # 批注和 RTL 文本
│           ├── connectors.py       # 连接线形状
│           ├── equations.py        # 公式插入
│           ├── effects.py          # 形状效果
│           ├── hyperlinks.py       # 超链接管理
│           ├── media.py            # 音频/视频媒体
│           ├── notes_rtl.py         # 演讲者备注和 RTL
│           ├── ole.py              # OLE 对象
│           ├── picture_effects.py   # 图片效果
│           ├── picture_fill.py      # 图片填充
│           ├── placeholders.py     # 占位符管理
│           ├── shape_fill.py       # 形状填充
│           ├── slide_header_footer.py # 幻灯片页眉/页脚
│           ├── themes.py           # 主题管理
│           ├── transitions.py      # 幻灯片切换
│           └── zoom.py             # 缩放设置
```

---

## 作为 Python 模块运行

```bash
# 直接使用 python -m 运行
python -m officecli create test.docx

# JSON 输出模式
python -m officecli --json view test.docx stats
```

---

## 使用场景

### AI Agent 使用

```bash
# 创建格式化报告
officecli create report.docx --title "AI 报告"
officecli add report.docx / --type paragraph --prop text="执行摘要"
officecli add report.docx / --type paragraph --prop bold=true --prop font-size=16pt --prop text="Q4 业绩"
officecli add report.docx / --type table --prop rows=5 --prop cols=3

# 批量模式执行多步操作
echo 'create output.docx
add output.docx / --type paragraph --prop text="标题"
add output.docx / --type paragraph --prop text="正文"' | officecli batch -
```

### 自动化 / CI 管道

```bash
# 在管道中验证文档
officecli validate report.docx

# 从模板生成报告
officecli merge template.docx --data @report_data.json -o report_$(date +%Y%m%d).docx

# 从电子表格提取数据
officecli --json get data.xlsx /sheet[1]/cell[A1] > cell_value.json
```

### 文档批处理

```bash
# 批量查找替换
officecli set document.docx / --find "公司A" --replace "公司B"

# 统一格式化所有段落
officecli set document.docx /paragraph --prop font-name=微软雅黑 --prop font-size=11pt

# 提取所有图片
officecli query document.docx picture | jq '.[].path'
```

---

## 配置

通过 `config` 命令管理配置：

```bash
# 查看当前配置
officecli config

# 设置配置值
officecli config set editor.theme dark
```

---

## 依赖说明

| 包名 | 版本要求 | 用途 |
|------|---------|------|
| `python-docx` | >=1.0.0 | 读写 .docx 文件 |
| `openpyxl` | >=3.1.0 | 读写 .xlsx 文件 |
| `python-pptx` | >=1.0.0 | 读写 .pptx 文件 |
| `lxml` | >=4.9.0 | XML 处理 |
| `Jinja2` | >=3.1.0 | 模板合并 |
| `click` | >=8.1.0 | CLI 框架 |
| `flask`（可选） | >=3.0.0 | Watch 服务器 |

---

## 联系
Email：2229029156@qq.com

## 许可证

Apache License 2.0 - 详见 [LICENSE](LICENSE)。


