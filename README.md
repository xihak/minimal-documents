# 简洁文档排版 · minimal-documents

让 Codex 在新建 Word 和 PDF 时默认使用黑白中文排版。编辑或转换已有文件时，沿用原文档的颜色、字体、表格、页眉、页脚和页码。用户当次明确提出的要求和指定模板优先。

## 在另一台电脑上安装

1. 下载并解压仓库，或用 Git 克隆。
2. 在个人技能目录下创建 `~/.codex/skills/minimal-documents/`。把 [SKILL.md](SKILL.md) 和 [scripts](scripts) 文件夹复制进去，保留 `scripts/layout.py` 的相对路径。Windows 上的 `~` 指用户主目录。
3. 要跨项目默认使用，将 [preferences.md](preferences.md) 的内容合并到 `~/.codex/AGENTS.md`。保留已有指令，不要重复添加。如果设置了 `CODEX_HOME`，请使用对应目录并调整偏好中的技能路径。
4. 打开新的 Codex 会话。也可以用 `$minimal-documents` 点名调用。

这些偏好配合现有的 Word 和 PDF 工具使用。只阅读或提取内容时，无需调整排版。

## 使用示例

- “把这份工作小结整理成 Word，再导出 PDF。” 无模板时使用下表的默认样式。
- “把活动日期改成六月九日。” 只修改指定日期，保留原稿与其他样式。
- “按公司模板排版，封面标题用蓝色。” 按模板和这次的颜色要求处理。

| 项目 | 默认格式 |
| --- | --- |
| 页面 | A4 纵向，四边 2.54 厘米，无额外装饰或页码 |
| 标题 | 黑体，主标题 16 磅居中，一级标题 14 磅左对齐 |
| 正文 | 宋体小四，英文和数字用 Times New Roman，1.5 倍行距，段后 6 磅，首行缩进两字 |
| 表格 | 11 磅，表头加粗，黑色细横线，无竖线、无底色，长表重复表头 |

## 可选的 Word 辅助脚本

[scripts/layout.py](scripts/layout.py) 仅用于无模板的新建文档。需要 Python 和 `python-docx`，实际字体显示取决于本机字体和渲染器。在仓库根目录运行以下命令检查生成的 DOCX 结构。

```sh
python -m pip install python-docx
python check.py .
```

脚本不直接编辑 PDF。交付前仍需渲染并检查最终页面。若 PDF 需要整页重排且会影响无关内容，先说明影响并征求意见。
