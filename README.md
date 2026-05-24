# 文件夹整理助手

Claude Code skill：扫描混乱文件夹，识别模糊命名、重复文件、嵌套目录，一键整理并生成 Excel 目录索引。

## 功能

- 扫描目录，自动识别模糊文件名（纯数字、系统生成名、过短名等）
- 读取文档内容（docx/pdf/pptx/md）自动建议新名称
- 检测重复文件（区分同内容双格式 vs 疑似副本）
- 检测嵌套套娃目录
- 生成带超链接、可折叠分级的 `文档目录索引.xlsx`

## 安装

### 1. 放入 skills 目录

将整个 `folder-organizer` 文件夹复制到：

```
C:\Users\你的用户名\.claude\skills\
```

最终结构：

```
.claude/skills/folder-organizer/
├── SKILL.md
└── scripts/
    ├── scan.py
    └── gen_index.py
```

### 2. 安装依赖

```bash
pip install openpyxl python-docx pypdf python-pptx
```

### 3. 使用

在 Claude Code 中输入 `/folder-organizer`，指定要整理的文件夹路径即可。

## 工作流程

1. **扫描提案** — 列出模糊文件、重复、嵌套问题
2. **迭代执行** — 确认方案 → 执行重命名/移动/合并
3. **生成索引** — 产出 Excel 目录，含超链接和折叠分组

## 依赖

- Python 3.8+
- openpyxl
- python-docx
- pypdf
- python-pptx

## 许可

随意使用和修改。
