# PPT生成器 / PowerPoint Generator

这个项目提供了一个Python脚本，用于生成专业的PowerPoint演示文稿。

## 项目结构

```
.
├── scripts/
│   └── create_presentation.py    # PPT生成脚本
├── deliverables/
│   └── AI_智能化业务升级方案.pptx  # 生成的演示文稿
├── requirements.txt               # Python依赖
└── README.md                      # 项目说明
```

## 功能特性

- 自动生成包含多种幻灯片类型的演示文稿（标题页、列表页、表格页）
- 支持中文内容和字体
- 专业的配色方案和排版
- 可自定义输出路径

## 安装依赖

```bash
# 创建虚拟环境
python3 -m venv .venv

# 激活虚拟环境
source .venv/bin/activate

# 安装依赖
pip install -r requirements.txt
```

## 使用方法

### 使用默认输出路径生成PPT

```bash
python scripts/create_presentation.py
```

这将在 `deliverables/AI_智能化业务升级方案.pptx` 路径生成演示文稿。

### 指定自定义输出路径

```bash
python scripts/create_presentation.py -o 输出路径/自定义文件名.pptx
```

## 生成的PPT内容

当前的演示文稿包含以下内容：

1. **标题页** - 智能化业务升级方案
2. **项目愿景与目标** - 项目核心目标和价值主张
3. **核心功能模块** - 系统功能架构说明
4. **实施计划** - 12周项目时间表（表格形式）
5. **成功衡量指标** - KPI与评估标准
6. **资源与分工** - 团队分工说明
7. **下一步行动** - 具体行动计划

## 自定义内容

要自定义PPT内容，请编辑 `scripts/create_presentation.py` 文件中的 `build_presentation()` 函数。

该脚本提供了三种主要的幻灯片类型：

- `add_title_slide(prs, title, subtitle)` - 添加标题页
- `add_bullet_slide(prs, title, bullet_items)` - 添加项目符号列表页
- `add_table_slide(prs, title, headers, rows)` - 添加表格页

## 技术栈

- **Python 3.12+**
- **python-pptx 0.6.23** - PowerPoint文件生成库

## 许可证

MIT License
