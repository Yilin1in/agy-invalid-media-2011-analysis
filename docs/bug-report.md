# Official Bug Report Template (Sanitized)

> 提交到官方表单时，可将下方 `<REDACTED_*>` 替换为你自己日志中的实际 Trajectory ID / Error ID / Trace ID。

---

## English Version

### Error Description
Calling `read_file` on `.docx` files triggers `HTTP 400 INVALID_ARGUMENT / INVALID_MEDIA (error_number: 2011)` from `cloudcode-pa.googleapis.com` in two separate cases—and critically, **permanently bricks the entire conversation**:

1. **Case 1 (WPS Office `CRC-32 = 0` on stored images):**
   - Trajectory ID: `<REDACTED_TRAJECTORY_ID_1>` | Error ID: `<REDACTED_ERROR_ID_1>` | Trace ID: `<REDACTED_TRACE_ID_1>`
   - Message: `"Unable to process input: the file or media data is empty, corrupted, or malformed."`
   - Cause: WPS Office writes `CRC-32 = 0x00000000` for uncompressed (`STORED`) embedded JPEG entries in `.docx` ZIP archives. Word/WPS open the file normally, but the backend rejects it even when `page_image` is requested.

2. **Case 2 (Valid MS Word 0-text image-only `.docx` with `ContentLayers: ["page_text"]`):**
   - Trajectory ID: `<REDACTED_TRAJECTORY_ID_2>` | Error ID: `<REDACTED_ERROR_ID_2>` | Trace ID: `<REDACTED_TRACE_ID_2>`
   - Message: `"Request contains an invalid argument."`
   - Cause: Even after re-saving the `.docx` with Microsoft Word (valid ZIP & CRC-32), requesting `ContentLayers: ["page_text"]` on an image-only `.docx` (0 words, embedded images only) fails with HTTP 400. By contrast, requesting `["page_image"]` on the exact same `.docx` succeeds, a `.docx` with 1 line of text + `["page_text"]` succeeds, and a 0-text scanned `.pdf` + `["page_text"]` succeeds gracefully (`"(No text was extracted from this page...)"`).

**Impact:** Because `read_file` attaches the binary to conversation history before server validation, the rejected attachment stays stuck in context permanently—every subsequent plain-text message (even `"hello"`) repeats HTTP 400, leaving the conversation unrecoverable, and the error never indicates which file failed.

*(Suggested fixes: handle 0-text `.docx` in `page_text` mode like `.pdf`; drop/replace rejected media on `INVALID_MEDIA` instead of bricking the session; tolerate `CRC-32 = 0` on `STORED` entries for WPS-generated Office files.)*

*Note: This bug report was diagnosed and drafted by Gemini Neon.*

### Steps to Reproduce
**Case 2 (reproducible with standard Microsoft Word or `scripts/generate_repro_samples.py`):**
1. Create a valid `.docx` file containing only embedded image(s) and **0 text** (or run `python scripts/generate_repro_samples.py` and use `samples/sample_zero_text_image_only.docx`).
2. Have the agent call `read_file` on that `.docx` with `DocumentOptions: {"StartPage": 1, "EndPage": 5, "ContentLayers": ["page_text"]}`.
3. Observe `read_file` returning locally, followed immediately by `HTTP 400 INVALID_MEDIA (2011): "Request contains an invalid argument."`.
4. Send any plain-text follow-up message (e.g., `"hello"`) in the same conversation — it continues to fail with the same HTTP 400 permanently.
5. *(Control check)* Call `read_file` on the exact same `.docx` in a fresh conversation with `ContentLayers: ["page_image"]`, OR use `samples/sample_minimal_text.docx` with `["page_text"]` — both succeed.

**Case 1 (WPS Office `.docx`):**
1. Generate `samples/sample_wps_bad_crc.docx` (a `.docx` where an embedded `STORED` JPEG has `CRC-32 = 0x00000000`).
2. Have the agent call `read_file` on it (with `page_text` and/or `page_image`).
3. Observe `HTTP 400 INVALID_MEDIA (2011): "Unable to process input: the file or media data is empty, corrupted, or malformed."` and permanent conversation bricking.

---

## 中文版

### 错误描述
使用 `read_file` 读取 `.docx` 文档时，在以下两种独立场景下都会触发服务端返回 `HTTP 400 INVALID_ARGUMENT / INVALID_MEDIA (error_number: 2011)`，且会**导致整个对话永久卡死无法恢复**：

1. **场景 1（WPS 生成的 `.docx` 嵌入图片 `CRC-32 = 0`）：**
   - 报错信息：`"Unable to process input: the file or media data is empty, corrupted, or malformed."`
   - 原因：WPS Office 对 `.docx` 中未压缩存储（`STORED`）的嵌入 JPEG 写入了 `CRC-32 = 00000000`，Word/WPS 可正常打开，但后端即使请求 `page_image` 也会直接拒收。
2. **场景 2（合法 MS Word 0 文字纯图片 `.docx` + `ContentLayers: ["page_text"]`）：**
   - 报错信息：`"Request contains an invalid argument."`
   - 原因：文档不含任何文字（0 字、仅含图片）时，请求 `page_text` 缺少类似 `.pdf` 的无文本兜底逻辑而直接报 400；同一文件改用 `page_image` 可正常读取。

*注：本反馈文稿由 Gemini Neon 协助排查并生成。*

### 重现步骤
1. 运行 `python scripts/generate_repro_samples.py -o samples` 生成最小复现样本。
2. 使用 `sample_zero_text_image_only.docx` 并以 `ContentLayers: ["page_text"]` 调用 `read_file` → 复现场景 2 与会话永久锁死。
3. 使用 `sample_wps_bad_crc.docx` 调用 `read_file` → 复现场景 1 与会话永久锁死。
