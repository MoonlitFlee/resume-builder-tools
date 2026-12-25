# 简历排版工具链（通用脚本）

从个人校招简历生成流水线中抽出的三个通用小工具：**零第三方依赖**（`measure_page.py` 需要本机 Chrome），用于「HTML → 单页 A4 Word / PDF 版面检查 / 自动量页」的排版工作流。

> 本仓库只包含通用工具与示例 HTML，不含任何个人简历内容、联系方式或证件照。

## 工具一览

| 文件 | 作用 | 依赖 |
|---|---|---|
| `html2docx.py` | 把单页简历 HTML 转成 `.docx`（手写 OOXML，`document.xml` + `styles.xml` + `zipfile`） | Python 标准库 |
| `pdf_layout.py`（原 `_pdf_pos.py`） | 解析 WPS 导出的 PDF 内容流，按 `BT` 块输出每行文字的 y / x / 字号 / 颜色 / 文本，用于核对 PDF 版面 | Python 标准库（zlib） |
| `measure_page.py` | 无头 Chrome 打开 HTML，量出 `.page` 内容实际高度（mm / px），用于判断是否超出一页 | 本机 Chrome / Edge（可用 `CHROME_PATH` 覆盖） |

## 用法

### 1. HTML → DOCX

```bash
python html2docx.py examples/demo.html out/demo.docx
# 可选：指定证件照
python html2docx.py input.html output.docx --photo assets/photo.jpg
```

- 输入 HTML 支持两套版式：旧版（`h1` + `.pos` + `.meta` + `.sec`）与 v6（`.nm` + `.pos` + `.sec-t` + `.it`）。
- 未提供照片且同目录无 `assets/photo.jpg` 时，页眉右侧留空，不写入图片关系。
- 版面常量（页边距、8.5pt 正文、固定行距等）在 `html2docx.py` 顶部，可按需调整。

### 2. 检查 PDF 版面

```bash
python pdf_layout.py resume.pdf
```

输出每行文字在页面上的坐标、字号、颜色，以及横线（分隔线）的位置。适用于排查 WPS 导出的单页简历是否溢出、对齐是否一致。

### 3. 量 HTML 页高

```bash
python measure_page.py path/to/resume.html 5.5
# 第二个参数：底部安全边距 mm，默认 5.5
```

脚本会把页面复制为同目录 `_probe3.html`，用无头 Chrome 打开并把 `.page` 内容高度写进 `document.title` 后读出；结束后删除临时文件。
Chrome 不在默认路径时：

```bash
set CHROME_PATH=C:\Program Files\Google\Chrome\Application\chrome.exe
```

## 设计说明

- **为什么手写 OOXML**：不依赖 `python-docx` / LibreOffice / Word COM，任何装 Python 的机器都能跑；HTML 与 DOCX 同源，避免两份内容分叉。
- **为什么不直接转 PDF**：PDF 由浏览器/WPS 打印生成，字体和字号会变化；DOCX 用于投递，PDF 用于预览，二者需要分别量页核对。
- **自动撑页/调参**：原流水线用 `measure_page.py` 的返回值循环调整字号与行距（最多 14 轮）；仓库保留测量与转换两个最小积木，可自行接入循环。

## 示例

`examples/demo.html` 是一个虚构的示例简历（电话为占位号码、邮箱为 `demo@example.com`），可直接用来测试 `html2docx.py`。

## 许可

MIT License，见 `LICENSE`。
