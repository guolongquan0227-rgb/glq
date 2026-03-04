# DOCX 论文格式化工具

一个最小可运行的 Web 工具：
- 上传原始论文 `.docx`
- 上传“论文格式要求” `.docx`
- 返回一个自动套用格式后的 `.docx`

## 运行

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python app.py
```

打开 `http://127.0.0.1:8000`

## 要求文件示例

在“格式要求.docx”里可以写成如下条目（中英文都支持部分关键词）：

- 字体：宋体
- 字号：12磅
- 行距：1.5倍
- 首行缩进：2字符
- 对齐：两端对齐
- 上边距：2.54cm
- 下边距：2.54cm
- 左边距：3.17cm
- 右边距：3.17cm

解析是规则匹配方式（不是大模型理解），建议按上述标签写得清晰明确。
