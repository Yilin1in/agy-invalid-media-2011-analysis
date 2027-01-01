# 完整排错复盘：如何剥离出两个叠加的 `HTTP 400 INVALID_MEDIA (2011)` Bug

## 1. 问题现象

在整理课程复习资料的工作区中，连续新开两个对话让 Agent 读取本地文档（含 `.docx`、旧版 `.ppt`、`.pdf`、`.txt`），均在第 1 轮调用 `read_file` 后立即报错：

```json
{
  "error": {
    "code": 400,
    "status": "INVALID_ARGUMENT",
    "details": [{ "reason": "INVALID_MEDIA", "metadata": { "error_number": "2011" } }],
    "message": "Unable to process input: the file or media data is empty, corrupted, or malformed."
  }
}
```

更严重的是：**此后在这两个对话里哪怕只发送“你好”，依然会立刻触发同一个 400 错误，整个对话彻底报废。** 且报错信息完全没有指明是哪一个文件出了问题。

---

## 2. 第一阶段排查：不污染当前会话，审计失败日志与二进制结构

为了避免在排查对话中直接调用 `read_file` 导致当前会话也跟着卡死，排查策略为：
1. **只读历史对话的 `transcript.jsonl`**：发现两次失败对话在崩溃前最后一步都同时对一个 `.docx` 和一个旧版 `.ppt` 调用了 `read_file`，两者都被缓存进 `.tempmediaStorage/` 并作为媒体附件随下一轮请求发往服务端。
2. **用 Python 对缓存副本做二进制体检**（不走模型 `read_file`）：
   - **旧版 `.ppt`**：OLE2 魔数 `D0 CF 11 E0 A1 B1 1A E1`、`PowerPoint Document` / `Pictures` 流、FAT 链全部完整，无加密。
   - **`.docx`（ZIP 归档）**：运行 `zipfile.ZipFile.testzip()` 直接失败——

```text
FAIL word/media/image1.jpeg  stored_crc=00000000  comp=0  err=Bad CRC-32
...
FAIL word/media/image8.jpeg  stored_crc=00000000  comp=0  err=Bad CRC-32
```

查看 `docProps/app.xml`，发现生成软件为 `<Application>WPS Office</Application>`：
- 8 张嵌入的 JPEG 图像数据本身完全正常（均有完整 `FF D8 ... FF D9` 标记），XML 文件也全都能正常解析；
- 但 WPS 在打包 `STORED`（未压缩，`comp=0`）媒体条目时，把 ZIP 头里的 `CRC-32` 全写成了 `00000000`。
- Microsoft Word / WPS 打开时对 `CRC=0` 宽容处理，因此用户日常双击完全看不出损坏；但严格遵循 ZIP 规范的解析器（Python `zipfile` 与云端解析服务）会立刻报 `Bad CRC-32`。

### 第一阶段修复
使用 Python 绕过源文件 CRC 校验读出无损字节，重新打包生成正确 CRC-32 的 `.docx`（`testzip()` 返回 `None`），同时顺手通过 PowerPoint COM 将工作区所有旧版 `.ppt` 转为 `.pptx`。

---

## 3. 反转：修复后新对话依然报 400，但报错文案变了！

本以为问题解决，但新开对话后依然在读取 `.pptx` + 修复版 `.docx` 后报 `HTTP 400 INVALID_MEDIA (2011)`——**然而细节发生了关键变化**：

- **修复前**：`"Unable to process input: the file or media data is empty, corrupted, or malformed."`
- **修复后**：`"Request contains an invalid argument."`

报错文案从“文件损坏”变成了“请求参数无效”，说明**第 1 个损坏点确实修掉了，请求穿过了 ZIP 校验层，撞上了藏在后面的第 2 个问题！**

---

## 4. 第二阶段排查：隔离 Subagent 控制变量矩阵

为了在不锁死主对话的前提下精准定位，利用独立上下文的只读子代理，每次只测**单个文件 + 单组参数**，设计了 7 组对照实验：

| # | 测试文件 | 文件特征 | `DocumentOptions.ContentLayers` | 结果 |
| :--- | :--- | :--- | :--- | :--- |
| 1 | 原版 WPS `.docx` | 8 张图 `CRC-32 = 0` | `["page_text", "page_image"]` | ❌ 400 `corrupted or malformed` |
| 2 | 修复 CRC 后的 `.docx` | CRC 正常，**0 文字纯图片** | `["page_text"]` | ❌ 400 `Request contains an invalid argument.` |
| 3 | MS Word 另存的 `.docx` | 标准 Word 文档，**0 文字纯图片** | `["page_text"]` | ❌ 400 `Request contains an invalid argument.` |
| 4 | MS Word 另存的 `.docx` | 标准 Word 文档，**0 文字纯图片** | **`["page_image"]`** | ✅ **成功**（页面图像清晰渲染） |
| 5 | 最小纯文本 `.docx` | 仅含 1 行文字 | `["page_text"]` | ✅ **成功** |
| 6 | 转换后的 `.pptx` | 含文字幻灯片（首张无字，其余有字） | `["page_text"]` | ✅ **成功** |
| 7 | 0 文字扫描版 `.pdf` | 纯图片 PDF（0 可提取文字） | `["page_text"]` & `["page_image"]` | ✅ **均成功**（`page_text` 优雅返回无文本提示） |

### 结论水落石出
对比实验 #3、#4、#5、#7 形成了完美闭环：
- 问题既不是 `.pptx`，也不是 WPS XML 残留；
- 真正的第二重根因是：**当 `.docx` 全文 0 文字（仅含图片）且调用方只请求 `ContentLayers: ["page_text"]` 时，服务端没有像 `.pdf` 那样返回“本页无可提取文本”的占位提示，而是生成空负载直接抛出 `HTTP 400 INVALID_MEDIA (2011): Request contains an invalid argument.`**！
- 而新对话中的 Agent 为了节省上下文 Token，习惯先用 `page_text` 探路，正好一脚踩中这个空文本 `.docx` 的服务端 Bug。

---

## 5. 最终解决与验证

将 0 文字纯图片 `.docx` 中的 8 张 JPEG 按 `word/document.xml` 顺序无损封装为 8 页 PDF 1.4（`DCTDecode` 直接嵌入原始 JPEG 字节，零重压缩画质损失）：
- `page_text` 模式：正常返回 8 页扫描页占位提示，**不再报错**；
- `page_image` 模式：每页题目与电路图清晰可读。

---

## 6. 排错方法论总结

1. **隔离故障域**：面对会污染会话状态的媒体接口错误，先查日志与本地二进制结构，再通过独立上下文做单变量探针，避免主环境被反复锁死。
2. **盯紧报错信息的细微变化**：当修复一个明确根因后错误码不变但 `message` 改变，往往意味着存在**叠加缺陷（Stacked Bugs）**，说明第一层问题已经解决、请求走到了更深一层代码路径。
3. **控制变量构建最小复现**：用 MS Word 另存版排除 WPS 干扰、用 1 行纯文本 `.docx` 排除 MIME 不支持、用 `page_image` 排除图片本身损坏、用纯图 `.pdf` 对比不同格式的行为差异，4 组对照一步锁定根因。
