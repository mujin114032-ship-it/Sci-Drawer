# Sci-Drawer

用 PowerPoint 原生对象绘制论文插图。模块、连线、文字和公式可以分别修改，图表可保留内嵌 Excel 数据。每页一张图，默认保存到 Windows 桌面的 `Sci-Drawer.pptx`，按项目名分节。

## 使用示例

> 使用 $sci-drawer 为“细胞分割”项目绘制编码器和解码器结构图。按论文中 150 mm 的图宽排版，先给我预览。

中文默认宋体，英文和数字默认 Times New Roman。优先嵌入 MathType 公式。检测不到 MathType 时先询问是否安装，跳过安装时使用 PowerPoint 自带公式。

## 字号

以整页插入 Word 后接近小四（12 磅）为目标。指定插图宽度时按指定值换算。否则从本机 Word 新建空白文档读取默认第一栏宽度，结合 PPT 页宽计算，在实测成功并据此绘图后提示：

**字号已经根据使用者的电脑实际校准。**

在 Word 中再次缩放图片，图内的字号也会同比变化。测量失败时请提供论文的实际插图宽度。

## 环境与安装

- Windows、桌面版 PowerPoint、Python 3.9 或更新版本，Python 依赖为 pywin32 和 lxml。
- 自动测量使用桌面版 Word。编辑图表数据使用 Excel。MathType 对象需要本机 MathType 和匹配位数的 MathPage.wll。PowerShell 脚本可在 pwsh 中运行。原生公式转换使用 Office 的 MML2OMML.XSL。
- 将 [sci-drawer](sci-drawer/) 目录放入 Codex 技能目录，默认路径为 `~/.codex/skills/sci-drawer`。在新会话中使用 `$sci-drawer`。详见 [技能说明](sci-drawer/SKILL.md)。

## 文件与预览

运行以下命令可读取图集信息和校准字号，图集缺失时仅返回新建时的默认尺寸。第二条命令按指定图宽换算，适用于没有 Word 的电脑。

```powershell
python -B -X utf8 sci-drawer/scripts/figures.py
python -B -X utf8 sci-drawer/scripts/figures.py --word-mm 150
```

追加脚本默认生成预演副本，带 `--commit` 才更新图集。工作目录中的 review 子目录可能包含图集旧版、草稿与预览，公开分享代码前请排除这些文件。
