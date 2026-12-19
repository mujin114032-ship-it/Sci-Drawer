# Sci-Drawer

**简体中文** · [English](README.en.md)

用 PowerPoint 原生对象绘制论文插图。模块、连线、文字和公式可以分别修改，图表可保留内嵌 Excel 数据。每页一张图，默认保存到 Windows 桌面的 `Sci-Drawer.pptx`，按项目名分节。

## 绘图示例 · 多尺度注意力分割网络

[![细胞分割网络示意图。上方为四级编码器、带通道注意力的跳跃连接和解码器，下方展开多尺度残差模块与 SE 门控。](examples/segmentation-network.png)](examples/segmentation-network.png)

**[下载可编辑的 PowerPoint 源文件（PPTX）](https://github.com/mujin114032-ship-it/Sci-Drawer/raw/refs/heads/main/examples/segmentation-network.pptx)** · [查看原尺寸图片](examples/segmentation-network.png)

在 Windows 桌面版 PowerPoint 中按 **Alt + F10** 打开选择窗格。可以单独移动特征层、调整连线，或在组合内选中一个细胞轮廓修改颜色。安装 MathType 后，双击任一公式或符号即可编辑，图中共嵌入 7 个 MathType 对象。

这张图为演示绘图而设计，细胞和掩膜均为矢量示意图。图 a 展示 U-Net 式编码器与解码器。图 b 用三条不同膨胀率的卷积分支提取多尺度特征，再通过残差连接融合。图 c 展示 SE 模块如何为通道分配权重。各模块的组合与参数用于示例，未复现某篇论文的完整模型或实验结果。[绘图与方法参考文献](#参考文献)

## 使用示例

> 使用 $sci-drawer 为“细胞分割”项目绘制编码器和解码器结构图。按论文中 150 mm 的图宽排版，先给我预览。

新图或整图改版时，Sci-Drawer 会结合本轮材料、会话和相关记忆判断图意，再检索同类论文。默认优先查中科院大类一区期刊或领域顶会，展示三张构图不同的论文原图及出处。可用的合格原图不足三张时，只展示核实过的选项。在线检索需要联网和查看论文原图的能力。

你可以回复“用 A 的布局和 C 的配色”“换一批”或“你来选”。选定风格后，Sci-Drawer 按你的方法和数据绘制可编辑的 PPT 对象。若要求先审图，仍会等你确认成图后再归档。局部修改、已有风格样图或要求直接画时跳过选图。

中文默认宋体，英文和数字默认 Times New Roman。优先嵌入 MathType 公式。检测不到 MathType 时先询问是否安装，跳过安装时使用 PowerPoint 自带公式。

## 字号

以整页插入 Word 后接近小四（12 磅）为目标。指定插图宽度时按指定值换算。否则从本机 Word 新建空白文档读取默认第一栏宽度，结合 PPT 页宽计算，在实测成功并据此绘图后提示：

**字号已经根据使用者的电脑实际校准。**

在 Word 中再次缩放图片，图内的字号也会同比变化。测量失败时请提供论文的实际插图宽度。

## 环境与安装

- Windows、桌面版 PowerPoint、Python 3.9 或更新版本，Python 依赖为 pywin32 和 lxml。
- 自动测量使用桌面版 Word。编辑图表数据使用 Excel。MathType 对象需要本机 MathType 和匹配位数的 MathPage.wll。PowerShell 脚本可在 pwsh 中运行。原生公式转换使用 Office 的 MML2OMML.XSL。
- 将 [sci-drawer](sci-drawer/) 目录放入 Codex 技能目录，默认路径为 `~/.codex/skills/sci-drawer`。在新会话中使用 `$sci-drawer`。详见 [技能说明](sci-drawer/SKILL.md)。
- 如需英文版，复制 [sci-drawer-en](sci-drawer-en/) 文件夹并使用 `$sci-drawer-en` 调用。两个版本都包含完整脚本，任选一个即可。

## 文件与预览

运行以下命令可读取图集信息和校准字号，图集缺失时仅返回新建时的默认尺寸。第二条命令按指定图宽换算，适用于没有 Word 的电脑。

```powershell
python -B -X utf8 sci-drawer/scripts/figures.py
python -B -X utf8 sci-drawer/scripts/figures.py --word-mm 150
```

追加脚本默认生成预演副本，带 `--commit` 才更新图集。工作目录中的 review 子目录可能包含图集旧版、草稿与预览，公开分享代码前请排除这些文件。

## 参考文献

1. **图 a · 编码器、解码器与跳跃连接**　Ronneberger, O., Fischer, P. & Brox, T. [U-Net: Convolutional Networks for Biomedical Image Segmentation](https://arxiv.org/abs/1505.04597). *MICCAI*, 2015.
2. **图 b · 多尺度空洞卷积**　Chen, L.-C., Papandreou, G., Schroff, F. & Adam, H. [Rethinking Atrous Convolution for Semantic Image Segmentation](https://arxiv.org/abs/1706.05587). *arXiv:1706.05587*, 2017.
3. **图 b · 残差连接**　He, K., Zhang, X., Ren, S. & Sun, J. [Deep Residual Learning for Image Recognition](https://openaccess.thecvf.com/content_cvpr_2016/papers/He_Deep_Residual_Learning_CVPR_2016_paper.pdf). *CVPR*, 2016.
4. **图 a、c · 通道注意力**　Hu, J., Shen, L. & Sun, G. [Squeeze-and-Excitation Networks](https://openaccess.thecvf.com/content_cvpr_2018/papers/Hu_Squeeze-and-Excitation_Networks_CVPR_2018_paper.pdf). *CVPR*, 2018.
5. **图 a · 特征层尺寸标注**　Andersson, T. R. et al. [Seasonal Arctic sea ice forecasting with probabilistic deep learning](https://doi.org/10.1038/s41467-021-25257-4). *Nature Communications* **12**, 5124 (2021). 绘图时参考了该文图 1 中 IceNet 的特征图数量与分辨率标注方式。
