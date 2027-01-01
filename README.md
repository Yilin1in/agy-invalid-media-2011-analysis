# Antigravity `read_file` DOCX `INVALID_MEDIA (2011)` — Root-Cause Analysis & Repair Toolkit

**中文** | [English](README_EN.md)

从一次神秘的 `HTTP 400 INVALID_MEDIA (2011)` 报错出发、通过 **7 组隔离对照实验** 剥离出 **两个叠加独立 Bug** 的完整排错复盘，附带零依赖 Python 检测/无损修复工具与最小复现脚本。

> **简述：** 当 Antigravity 2.43.1 使用 `read_file` 读取本地 `.docx` 文档时，连续踩中两个互相叠加的缺陷——（1）**WPS Office 写入的 `CRC-32 = 0` ZIP 校验和异常**；（2）**服务端解析“0 文字纯图片 `.docx` + `ContentLayers=["page_text"]`”时缺少无文本兜底而抛 400**——并且由于媒体附件一旦进入上下文就会永久残留，报错会**彻底锁死整个对话**。

---

## 仓库结构

```text
.
├── README.md                         # 项目总览与快速上手（中文）
├── README_EN.md                      # Project overview & quick start (English)
├── LICENSE                           # MIT License
├── .gitignore
├── docs/
│   ├── investigation.md              # 完整排查过程、二进制分析与 7 组对照实验矩阵
│   └── bug-report.md                 # 已脱敏的官方反馈稿模板（中英双语）
├── scripts/
│   ├── check_and_fix_docx.py         # 纯标准库 CLI：检测/无损修复 CRC-32、检测 0 文字 .docx、无损转 PDF
│   ├── generate_repro_samples.py     # 一键生成 3 个无版权最小复现样本（坏 CRC / 0 文字纯图 / 对照组）
│   └── convert_ppt_to_pptx.ps1       # Windows PowerShell：调用本机 PowerPoint COM 批量 .ppt -> .pptx
└── tests/
    └── test_repro_and_fix.py         # 端到端单元测试（覆盖样本生成、异常检测、CRC 修复与无损 PDF 导出）
```

---

## 发现的两个叠加 Bug

| 编号 | 触发条件 | 服务端返回 | 本质原因 |
| :--- | :--- | :--- | :--- |
| **Bug #1** | WPS Office 生成的 `.docx`（`STORED` 未压缩嵌入图片 `CRC-32 = 0x00000000`） | `HTTP 400 INVALID_MEDIA (2011)`: `Unable to process input: the file or media data is empty, corrupted, or malformed.` | WPS 省略了未压缩图片条目的 ZIP CRC-32；Word/WPS 宽容打开，严格解析器（Python `zipfile` / 服务端解析器）直接拒收 |
| **Bug #2** | 任意合法 `.docx`（含 MS Word 重新另存）**0 文字、仅含嵌入图片** + `ContentLayers: ["page_text"]` | `HTTP 400 INVALID_MEDIA (2011)`: `Request contains an invalid argument.` | `.pdf` 在 `page_text` 模式下遇到无文本扫描页会优雅返回占位提示，但 `.docx` 缺少无文本兜底而直接抛 400 |
| **连带影响** | 上述任一报错发生后 | 同一对话内后续任意纯文本消息（如“你好”）持续 400 | `read_file` 已将媒体附件写入上下文历史，服务端拒收后不会自动剔除，导致**会话永久卡死** |

> 完整实验矩阵与技术细节见 [`docs/investigation.md`](docs/investigation.md)。

---

## 快速使用（仅需 Python 3.9+，零第三方依赖）

### 1. 扫描工作区文件是否存在隐患
```bash
python scripts/check_and_fix_docx.py /path/to/your/workspace
```
输出会标出：
- `BAD_CRC(N)`：存在 ZIP CRC-32 校验异常（常见于 WPS 文档）
- `ZERO_TEXT_IMAGE_ONLY(N imgs)`：0 文字纯图片 `.docx`（易触发 `page_text` 400 崩溃）
- 旧版 `.ppt` OLE2 结构与 `.pdf` 基础完整性检查结果

### 2. 一键无损修复
```bash
# 修复 WPS 造成的 Bad CRC-32（默认保留 .orig 备份）
python scripts/check_and_fix_docx.py /path/to/file.docx --fix-crc

# 将 0 文字纯图片（JPEG）.docx 无损封装为多页 PDF（DCTDecode 零重压缩）
python scripts/check_and_fix_docx.py /path/to/file.docx --to-pdf
```

### 3. 生成最小复现样本 & 运行测试
```bash
# 生成 3 个合成最小测试 .docx 到 samples/
python scripts/generate_repro_samples.py -o samples

# 运行完整单元测试
python -m unittest discover -s tests -v
```

### 4. Windows 批量将旧版 `.ppt` 转为 `.pptx`
```powershell
powershell -ExecutionPolicy Bypass -File scripts/convert_ppt_to_pptx.ps1 -Path "D:\slides"
# 如确认无误后自动删除原 .ppt，可追加 -DeleteOriginals
```

---

## 致谢与说明

- 本仓库所有测试样本均为程序合成的 1×1 像素 JPEG 与最小 OOXML 结构，**不包含任何私人数据**。
- Bug 排查过程与复现框架由我与 **Gemini Neon** 协作完成。
