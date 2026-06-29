# PPTreuseskill

复用 PPT 母版，基于企业 PPTX 模板精确复用布局、风格、字体、配色，生成新的可编辑 PowerPoint 文件。

## 快速开始

```bash
# 1. 安装依赖
pip install python-pptx

# 2. 分析母版（可选，已有映射文件可跳过）
python pptx_reuse.py analyze 母版.pptx -o ppt_template_analysis.json

# 3. 编辑内容文件 example_content.json

# 4. 生成新 PPT
python pptx_reuse.py build 母版.pptx ppt_template_analysis.json example_content.json -o 新PPT.pptx --assets ./images
```

## 核心特性

- 逐页克隆母版，100% 保留原布局
- 文本替换保留原字体、字号、颜色、粗细
- 图片替换保持原位置和尺寸
- 支持组合形状内嵌文本定位
- 可通过 content.json 无限扩展页数

## 文件说明

| 文件 | 说明 |
|------|------|
| `pptx_reuse.py` | 核心脚本，提供 analyze / build 两个子命令 |
| `ppt_template_analysis.json` | 母版映射分析，描述每页可替换槽位 |
| `example_content.json` | 内容文件示例 |
| `SKILL.md` | Claude skill 指令 |

## 与火山生图结合

如需为封面、章节页、图文页生成背景图，可配合 `volc-image-gen` 使用：

```bash
python volc_image_gen.py "抽象科技背景，深蓝色渐变，适合PPT封面" -o images/cover_bg.png --no-watermark
```

建议单套 PPT 最多生成 5 张图片以控制成本。

