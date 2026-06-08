# md2docx

将 Markdown 文件转换为格式化的 Word 公文文档（GB/T 9704-2012 风格）。

## 安装

```bash
# 通过 pip 安装
pip install git+https://github.com/raawaa/md2docx.git

# 或使用 uv
uv tool install git+https://github.com/raawaa/md2docx.git
```

## 使用

```bash
# 基本用法
md2docx 输入文件.md -o 输出文件.docx

# 指定样式模板（默认：公文）
md2docx 输入文件.md -t 公文 -o 输出文件.docx

# 也可用 python -m
python -m md2docx 输入文件.md -o 输出文件.docx
```

## 格式映射

| Markdown | Word 样式 | 字体 | 字号 | 说明 |
|----------|-----------|------|------|------|
| `#` | **Title** | 华文中宋 | 22pt | 公文标题，加粗居中 |
| `##` | **Heading 1** | 黑体 | 16pt | 一级标题（一、） |
| `###` | **Heading 2** | 楷体 | 16pt | 二级标题（（一）） |
| `####` | **Heading 3** | 仿宋 | 16pt | 三级标题（1.） |
| `#####` | **Heading 4** | 仿宋 | 16pt | 四级标题（（1）） |
| 正文 | **公文正文** | 仿宋 | 16pt | 首行缩进2字符，固定行距30磅 |
| `> 引用` | **公文主送** | 仿宋 | 16pt | 无缩进，固定行距30磅 |

## 页面设置

- 纸张：A4（210mm × 297mm）
- 页边距：上 3.7cm / 下 3.5cm / 左 2.8cm / 右 2.6cm
- 行距：固定 30 磅

## 字体说明

生成的文档使用了以下中文字体，系统需安装后才能正确显示：

| 字体 | 用途 | Windows | macOS |
|------|------|---------|-------|
| 华文中宋 | 标题 | 系统自带 | 系统自带 |
| 黑体 | 一级标题 | 系统自带 | 系统自带 |
| 楷体 | 二级标题 | 系统自带 | 系统自带 |
| 仿宋 | 正文 | 系统自带 | 系统自带 |

## 依赖

- Python >= 3.10
- [python-docx](https://github.com/python-openxml/python-docx)

## 许可证

[MIT](LICENSE)
