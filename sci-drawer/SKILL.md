---
name: sci-drawer
description: 用桌面 PowerPoint 绘制或修改可逐项编辑的论文插图、神经网络结构图、原理图、流程图、科研数据图和组合图。适用于论文绘图、按参考图重绘、MathType 公式、按 Word 小四排版，以及把图加入桌面“Sci-Drawer.pptx”项目节。单纯咨询、普通汇报幻灯片或只求独立位图时按实际请求选择。
---

# Sci-Drawer

默认在 Windows 本地完成。用户明确指定的文件、格式、字体、版面和项目名优先。下文的脚本位于本技能 scripts 目录，使用绝对路径调用。工作脚本、测试与备份放在本次任务的 work 目录。

## 构图与对象

- 一张图占满一页。整页就是导出或截图边界，四周留少量均匀空白。用白底、有限的功能配色、清楚的层次、对齐的模块和明确的箭头。按复杂度选择总图加局部展开，子图编号和标题简短。避免页眉、页码、装饰、底注和流程说明。项目名及图名放在节与标签里。
- 用本机 PowerPoint COM 或原生 DrawingML 生成可编辑对象。每个模块、文本、特征平面、算子、标注和连接线独立命名，便于在 Alt+F10 选择窗格定位。必要时按语义组合，保留组内子对象。连接线优先用 ConnectorFormat.BeginConnect / EndConnect 锚定，移动后检查。保留数学对象的独立编辑能力。
- 图表优先 PowerPoint 原生图表加内嵌 Excel，保留数据与计算逻辑，验证“编辑数据”。照片和实测栅格各自作为可替换素材，注释、尺度尺、箭头、文字分离。只在确有必要时保留局部位图，并说明范围。遵循实际网络、数据和统计口径。只在示例任务中使用明确标识的模拟数据。
- 先从用户说明、当前论文、实际项目或已有节名判断项目名。避免拿临时目录、时间戳或图名猜项目名。确实不明时询问项目名，同时先完成独立草稿。用户只要技能或咨询时不向图集添加示例。

## 尺寸和字体

运行 python -B -X utf8 "<scripts>/figures.py" 获取实际桌面路径、页宽高、项目节、字号 pt 和 MathType 注册状态。依赖本机 PowerPoint、pywin32、lxml，自动测量还需要 Word 桌面版。已有文件沿用页面尺寸，首次建库默认 960 × 540 磅。

- 中文用宋体（SimSun），英文及数字用 Times New Roman，包括图例、坐标轴、刻度和混排。分别指定 NameFarEast 与 NameAscii 或 a:ea 与 a:latin。禁用自动缩小字体。
- 目标为整页图插入 Word 后，普通文字接近小四（12 磅）。PPT 字号 = 12 × 幻灯片宽度（磅）÷ 图片在 Word 中的宽度（磅）。截图分辨率影响清晰度，插入时的图片宽度决定最终字号。
- 优先使用论文模板的实际插图宽度，考虑单栏、跨栏与指定尺寸。用 --word-mm 或 draft 的 word_mm 参数传入毫米数。否则在使用者电脑上用独立 Word 实例新建空白文档，读取第一栏宽度后关闭，不保存。以当前 PPT 的实际页宽换算字号，按返回的 pt 排版。
- width_source 为 word_default_column 且已按实测值排版后，可说明“**字号已经根据使用者的电脑实际校准。**”并给出适用图宽。若为 specified_width，则说明按指定图宽换算。测量失败时先从论文模板取得图宽，仍缺少时询问使用者，不套用其他电脑的数值。
- 正文、图例、刻度和公式主体均以换算值为基准。标题可略放大。拥挤时先缩写、换行、调整结构或拆分局部图，保留正常字号。按整页实际缩放预览，检查遮挡、留白及字体替换。

## 本地绘图

把 scripts 路径加入工作脚本的 sys.path。用从未占用的临时文件名创建一页草稿。示意代码中的坐标单位为磅，应根据实际画幅重排。

    from figures import draft, label
    with draft("work/figure.pptx") as (slide, cfg):
        w, h = cfg["width"], cfg["height"]
        box = slide.Shapes.AddShape(1, .2*w, .2*h, .6*w, .14*h)
        box.Fill.ForeColor.RGB = 0xF7EBDC
        label(box, "特征融合 Feature fusion", cfg["pt"], "融合模块")

用户另指定图集时，给 draft 传 target 并给归档脚本传同一个 --target。优先在用户最新版本上做局部修改，避免重生成覆盖手工调整。明确要求改原页时，用备份副本定位目标页更新；新增图走下面的追加流程。

## 公式

1. 优先使用本机 MathType 可编辑 OLE 对象。检查 Equation.DSMT4 和与进程位数匹配的 MathPage.wll。已有自定义安装路径就用 -Library 指定。检测异常先核实安装位置和可用性。
2. 公式清单使用 UTF-8 JSON 数组。x、y 是中心点坐标，pt 是目标字号。按当前草稿生成清单，例如用 Python 的 json.dumps([{"name":"平均值","tex":r"y=\frac{a+b}{2}","x":w/2,"y":h/2,"pt":cfg["pt"]}], ensure_ascii=False) 写入 UTF-8 文件。用独立 PowerShell 进程运行下列命令，输出到新文件。用 -FullPt 传入 MathType 设置的“完整”字号，默认 12 磅。重新打开并检查公式内容、尺寸及可编辑性。

    pwsh -NoProfile -File "<scripts>/mathtype.ps1" -Source work/figure.pptx -Output work/formula.pptx -Equations work/eq.json

3. 未检测到可用 MathType 时，询问“这台电脑是否已安装 MathType？如果还没安装，是否需要安装？也可以直接用 PowerPoint 自带公式。”已安装则先定位并重试。确认没有且未要求安装，或选择跳过安装，默认用 PowerPoint 原生公式。未答复期间继续构图，先保留原生公式草稿。安装另需明确授权。
4. 原生公式使用 Office OMML，保留数学字体与公式结构。先在 JSON 中将 tex 换成带 MathML 命名空间的 mathml 字段并增加框宽 w、框高 h，保留 name、x、y、pt，再运行 native_math.py。可在命令末尾给出本机 Office 的 MML2OMML.XSL 路径。

    python -B "<scripts>/native_math.py" work/figure.pptx work/formula.pptx work/eq-native.json

数学公式应可再次编辑，严禁用截图、轮廓化文字或裸 TeX 冒充公式。公式走哪条路径都应在合并后复查。

## 追加至图集

默认目标为 Windows 实际桌面下的“Sci-Drawer.pptx”。明确指定只交单独文件时跳过合并。每次使用经检查的一页草稿，含公式时使用已加入公式的版本。

    python -B -X utf8 "<scripts>/figures.py" --source work/formula.pptx --project "实际项目名" --title "简短图名" --commit

- 省略 --commit 可在草稿旁 review 子目录做预演并查看 preview.png。预演只在副本上进行。若使用者要求先审图，等待通过后再执行 --commit。其他情况按授权完成追加。多图按目标顺序逐页提交，每次从最新版读取。
- 同名节追加到节末，新项目在末尾创建同名节。每页写入页名、PROJECT 和 FIGURE 标签。旧库尚无节时保留旧页顺序并统一归到“原有页面”。目标缺失时自动新建。保护旧页、其他节、图表、公式与用户修改。
- 脚本在工作副本插入、保存、重开检查，再更新目标。旧版备份在 review 目录。遇到占用、同名节歧义或文件变化，保护最新版本，保留独立草稿。先尝试安全定位和基于最新文件重试，避免重复插入，必要时说明具体阻碍。
- 查看最终预览，核查节名、页码、可编辑性与缩放效果。交付时简报项目节和页码，说明实际公式类型与例外。需要预览时优先直接导出整页 PNG 或 PDF，保留 PPTX 源对象。
