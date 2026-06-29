---
name: yn-enterprise-ppt
aliases:
  - yn企业模板生成
description: 基于企业 PPT 母版精确复用布局、风格、字体、配色，生成新的可编辑 PowerPoint 文件。Use when the user wants to reuse an existing PPTX master template to create a new deck with the exact same visual design.
---

# YN 企业模板生成

基于企业 PPT 母版，逐页克隆并替换内容，完全保留原模版的布局、配色、字体、形状和装饰元素。

## 何时使用

- 用户说"用这个模板生成新 PPT"
- 需要保持企业 VI 一致性
- 已有母版 PPTX，只需更换文字和图片
- 要求"完全复用"、"保留风格"

## 工作流

### 第一步：准备素材

需要三个文件：

1. **母版 PPTX**（如 `PPT模板_副本.pptx`）
2. **映射文件**（`ppt_template_analysis.json`）：由分析脚本生成，描述每页可替换的内容槽位
3. **内容文件**（`content.json`）：用户填写的新内容

### 第二步：分析母版

```bash
python pptx_reuse.py analyze 母版.pptx -o ppt_template_analysis.json
```

### 第三步：编写内容文件

```json
{
  "title": "新演示文稿",
  "pages": [
    {
      "source_index": 1,
      "role": "cover",
      "content": [
        {"slot": "cover_title", "value": "企业数字化转型"}
      ]
    },
    {
      "source_index": 2,
      "role": "objectives",
      "content": [
        {"slot": "page_title", "value": "核心目标"},
        {"slot": "objective_header", "value": "核心目标"},
        {"slot": "objective_subtitle", "value": "CORE OBJECTIVES"},
        {"slot": "objective_text_1", "value": "提升运营效率 30%"},
        {"slot": "objective_text_2", "value": "降低人工成本"},
        {"slot": "objective_text_3", "value": "数据驱动决策"},
        {"slot": "objective_text_4", "value": "构建数字中台"}
      ]
    },
    {
      "source_index": 3,
      "role": "contents",
      "content": [
        {"slot": "contents_en", "value": "CONTENTS"},
        {"slot": "contents_cn", "value": "目录"},
        {"slot": "chapter_title_1", "value": "行业背景"},
        {"slot": "chapter_title_2", "value": "解决方案"},
        {"slot": "chapter_title_3", "value": "实施路径"},
        {"slot": "chapter_title_4", "value": "预期收益"}
      ]
    },
    {
      "source_index": 4,
      "role": "chapter_divider",
      "content": [
        {"slot": "chapter_label", "value": "第一章"},
        {"slot": "chapter_title", "value": "行业背景"}
      ]
    },
    {
      "source_index": 5,
      "role": "content_title",
      "content": [
        {"slot": "section_title", "value": "1.1 传统制造业面临的挑战"}
      ]
    },
    {
      "source_index": 6,
      "role": "content_visual",
      "content": [
        {"slot": "background_image", "value": "cover_bg.png"},
        {"slot": "visual_title_line1", "value": "数据赋能"},
        {"slot": "visual_title_line2", "value": "智能制造"}
      ]
    },
    {
      "source_index": 7,
      "role": "closing",
      "content": [
        {"slot": "closing_word1", "value": "感谢"},
        {"slot": "closing_word2", "value": "聆听"}
      ]
    }
  ]
}
```

### 第四步：生成新 PPT

```bash
python pptx_reuse.py build 母版.pptx ppt_template_analysis.json content.json -o 新PPT.pptx --assets ./images
```

## 内容槽位语义标签

| 标签 | 所在页 | 说明 |
|------|--------|------|
| `cover_title` | 封面 | 主标题 |
| `cover_image` | 封面 | 装饰图片 |
| `page_title` | 学习目标页 | 页面标题 |
| `objective_header` | 学习目标页 | 左侧大标题 |
| `objective_subtitle` | 学习目标页 | 英文副标题 |
| `objective_text_1~4` | 学习目标页 | 4 个目标文字 |
| `contents_en` | 目录页 | 英文标题 |
| `contents_cn` | 目录页 | 中文标题 |
| `chapter_title_1~4` | 目录页 | 4 个章节标题 |
| `chapter_label` | 章节分隔页 | 章节标签 |
| `chapter_title` | 章节分隔页 | 章节标题 |
| `section_title` | 内容页 | 小节标题 |
| `background_image` | 图文页 | 全页背景图 |
| `visual_title_line1` | 图文页 | 标题第一行（橙色） |
| `visual_title_line2` | 图文页 | 标题第二行（蓝色） |
| `closing_word1` | 结束页 | 第一个词（蓝色） |
| `closing_word2` | 结束页 | 第二个词（橙色） |

## 扩展更多页面

如果新 PPT 页数超过 7 页，可以重复调用 `content_title`（第 5 页）或 `content_visual`（第 6 页）作为内容页：

```json
{
  "source_index": 5,
  "role": "content_title",
  "content": [{"slot": "section_title", "value": "1.2 市场规模与趋势"}]
}
```

## 与火山生图结合

可选：使用 `volc-image-gen` 为封面、章节页、图文页生成背景图，放入 `images/` 目录并在内容文件中引用。

为控制成本，建议单套 PPT 最多生成 5 张图片，优先用于：封面、章节分隔页、关键视觉页。

## 仓库结构

```
.
├── pptx_reuse.py              # 核心脚本
├── ppt_template_analysis.json # 母版映射分析
├── example_content.json       # 内容文件示例
├── README.md                  # 使用说明
└── SKILL.md                   # 本文件
```

## 安装依赖

```bash
pip install python-pptx
```

## 注意事项

- 母版应使用空白布局 + 自由形状，本工具通过克隆整页实现精确复用
- 文字替换会保留原有字体、字号、颜色、粗细
- 图片替换会保持原有位置和尺寸
- 未映射的装饰性元素保持不变
