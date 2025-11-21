# PPT 生成器 / PowerPoint Generator

这是一个使用 Python 自动生成 PowerPoint 演示文稿的工具。

This is a tool for automatically generating PowerPoint presentations using Python.

## 功能特性 / Features

- 📊 支持多种幻灯片布局（标题页、内容页、两栏布局、引用页等）
- 🎨 使用简单的 JSON 配置文件定义演示内容
- 🚀 命令行界面，快速生成演示文稿
- 🔧 支持自定义标题、副标题和作者信息

- 📊 Supports multiple slide layouts (title slide, content, two-column, quote, etc.)
- 🎨 Define presentation content using simple JSON configuration
- 🚀 Command-line interface for quick generation
- 🔧 Supports custom title, subtitle, and author information

## 安装 / Installation

1. 克隆本仓库 / Clone this repository:
```bash
git clone <repository-url>
cd <repository-directory>
```

2. 安装依赖 / Install dependencies:
```bash
pip install -r requirements.txt
```

## 使用方法 / Usage

### 基本使用 / Basic Usage

使用默认配置生成演示文稿 / Generate a presentation using default configuration:

```bash
python generate_ppt.py
```

这将在 `output/generated_presentation.pptx` 生成一个示例演示文稿。

This will generate a sample presentation at `output/generated_presentation.pptx`.

### 使用自定义配置 / Using Custom Configuration

```bash
python generate_ppt.py --config my_config.json --output my_presentation.pptx
```

### 命令行参数覆盖 / Command-line Override

```bash
python generate_ppt.py --title "我的项目汇报" --subtitle "2024 Q4" --author "张三"
```

## 配置文件格式 / Configuration File Format

配置文件是一个 JSON 文件，包含演示文稿的结构和内容。

The configuration file is a JSON file containing the structure and content of the presentation.

示例配置 / Example configuration:

```json
{
  "title": "我的演示标题",
  "subtitle": "副标题",
  "author": "作者姓名",
  "slides": [
    {
      "layout": "title_slide"
    },
    {
      "layout": "section_header",
      "title": "章节标题",
      "subtitle": "章节副标题"
    },
    {
      "layout": "title_and_content",
      "title": "内容页标题",
      "bullets": [
        "要点一",
        "要点二",
        "要点三"
      ]
    },
    {
      "layout": "two_content",
      "title": "两栏布局",
      "left_bullets": [
        "左侧要点一",
        "左侧要点二"
      ],
      "right_bullets": [
        "右侧要点一",
        "右侧要点二"
      ]
    },
    {
      "layout": "quote",
      "title": "引用",
      "quote": "这是一段引用文字",
      "attribution": "引用来源"
    }
  ]
}
```

可以直接运行仓库中的 `examples/simple_example.json`：

```bash
python generate_ppt.py --config examples/simple_example.json --output output/simple_example.pptx
```

## 支持的幻灯片布局 / Supported Slide Layouts

- `title_slide` - 标题页 / Title slide
- `section_header` - 章节标题页 / Section header
- `title_and_content` - 标题和内容页 / Title and content
- `two_content` - 两栏内容页 / Two-column content
- `quote` - 引用页 / Quote slide

## 示例 / Examples

- `examples/simple_example.json`：最轻量的演示示例，适合了解配置格式。
- `examples/business_report.json`：季度业务汇报模板，包含章节、双栏与引用等布局。

项目包含了一个默认配置，演示了如何创建一个完整的项目汇报演示文稿。

The project includes a default configuration that demonstrates how to create a complete project presentation.

运行默认示例 / Run the default example:

```bash
python generate_ppt.py
```

## 依赖项 / Dependencies

- `python-pptx` - Python library for creating and updating PowerPoint files

## 许可证 / License

MIT License

## 贡献 / Contributing

欢迎提交 Issue 和 Pull Request！

Issues and Pull Requests are welcome!
