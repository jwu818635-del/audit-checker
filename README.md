# 审计底稿自查器

**审计工作底稿符合性检查工具** — 纯前端静态应用，可一键部署到 GitHub Pages。

底稿文件**仅在浏览器本地解析，不上传任何服务器**。唯一需要联网的是 AI 复核（调用用户自己的 API Key）。

---

## 功能一览

| 功能 | 说明 |
|------|------|
| 规则引擎（8 条） | 公式错误、勾稽校验≠0、合计与明细不符、借贷不平、函证覆盖率不足、未回函无替代程序、程序表未标记执行、索引引用缺失 |
| AI 符合性复核 | 对照甲方要求逐条核查底稿，补充实质性/逻辑性问题 |
| 手动模式（默认） | 生成提示词 → 复制到 DeepSeek/Claude/ChatGPT → 贴回 JSON |
| 直连模式 | 填入 API Key，浏览器直接调用（可能受 CORS 限制） |
| 导出 | Markdown 报告 + JSON 报告 |

---

## 部署到 GitHub Pages

```bash
# 1. 在 GitHub 创建仓库（如 audit-checker）

# 2. 将本项目推送到 main 分支
git init
git add .
git commit -m "initial commit"
git remote add origin https://github.com/<你的用户名>/audit-checker.git
git push -u origin main

# 3. 在仓库 Settings → Pages → Source 选择 main 分支根目录（/root）
# 4. 稍等 1-2 分钟，访问 https://<你的用户名>.github.io/audit-checker/
```

> **要求**：仓库为 Public，或使用 GitHub Pro/Team 的 Private Pages。

---

## 本地试用

直接用浏览器打开 `index.html` 即可（双击）。SheetJS、mammoth.js、pdf.js 均已自托管到 `vendor/` 目录，无需联网（AI 复核除外）。

---

## 第三方库来源与自托管说明

| 库 | 版本 | 官方来源 | 本地路径 |
|----|------|----------|----------|
| SheetJS (xlsx) | 0.20.3 | https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js | `vendor/xlsx.full.min.js` |
| mammoth.js | 1.8.0 | https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.8.0/mammoth.browser.min.js | `vendor/mammoth.browser.min.js` |
| pdf.js | 3.11.174 | https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js | `vendor/pdf.min.js` |
| pdf.js Worker | 3.11.174 | https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js | `vendor/pdf.worker.min.js` |

### 手动重新下载

如 vendor 文件丢失，可在浏览器地址栏打开上方 URL 另存为，或使用 PowerShell：

```powershell
$v = ".\vendor"
Invoke-WebRequest "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js" -OutFile "$v\xlsx.full.min.js"
Invoke-WebRequest "https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.8.0/mammoth.browser.min.js" -OutFile "$v\mammoth.browser.min.js"
Invoke-WebRequest "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js" -OutFile "$v\pdf.min.js"
Invoke-WebRequest "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js" -OutFile "$v\pdf.worker.min.js"
```

---

## AI 两种模式说明

### 手动模式（推荐，零配置，必定可用）

1. 上传底稿（+ 甲方要求可选）后点击「开始自查」
2. 点击「复制提示词」
3. 打开 [DeepSeek](https://chat.deepseek.com)、[Claude](https://claude.ai) 或 [ChatGPT](https://chatgpt.com)，粘贴提示词
4. 将 AI 的回复（JSON 部分）粘贴到工具的输入框，点击「解析并合并结果」

> **为什么推荐手动模式？** GitHub Pages 是静态站点，浏览器从 pages 域直连 LLM API 会遇到 CORS（跨域）限制。手动模式完全绕过这一问题。

### 直连模式

1. 打开设置（⚙），切换到「直连模式」
2. 填入 API 地址、模型名称、API Key（Key 只存在浏览器 localStorage，不发到任何第三方）
3. 点击「一键调用 AI 复核」

**CORS 问题与 Cloudflare Worker 代理**

如果出现「直连被浏览器拦截」，可自建代理：

```javascript
// Cloudflare Worker 示例（新建 Worker，粘贴以下代码）
export default {
  async fetch(request, env) {
    if (request.method === 'OPTIONS') {
      return new Response(null, {
        headers: {
          'Access-Control-Allow-Origin': '*',
          'Access-Control-Allow-Methods': 'POST, GET, OPTIONS',
          'Access-Control-Allow-Headers': 'Content-Type, Authorization',
        }
      });
    }
    const target = 'https://api.deepseek.com' + new URL(request.url).pathname;
    const resp = await fetch(target, {
      method: request.method,
      headers: request.headers,
      body: request.body
    });
    const newResp = new Response(resp.body, resp);
    newResp.headers.set('Access-Control-Allow-Origin', '*');
    return newResp;
  }
};
```

部署后将 Worker URL 填入工具设置的「API 地址」栏。

---

## 如何换用其他 AI 接口

工具使用 OpenAI 兼容格式，兼容所有支持 `/v1/chat/completions` 的服务：

| 服务 | API 地址 | 模型示例 |
|------|----------|----------|
| DeepSeek（默认） | `https://api.deepseek.com/v1` | `deepseek-chat` |
| OpenAI | `https://api.openai.com/v1` | `gpt-4o` |
| Claude (via proxy) | `https://your-proxy.com/v1` | `claude-sonnet-4-6` |
| 本地 Ollama | `http://localhost:11434/v1` | `qwen2.5:7b` |

在设置面板填入对应的地址和模型名即可。

---

## 隐私声明

- 上传的审计底稿（.xlsx）、甲方要求（.docx/.pdf）均**仅在浏览器本地处理**
- 文件内容不发送给任何第三方服务器
- 使用 AI 复核时，底稿的**部分文字内容**（序列化后，最多约 9000 字）会随提示词发送给你选择的 AI 服务；如选用手动模式，发送与否完全由你控制
- API Key 存储在浏览器 `localStorage`，不离开本地设备

---

## 文件结构

```
audit-checker/
├── index.html              # 单页应用主文件
├── styles.css              # 样式（中文字体、印章标签、响应式）
├── app.js                  # 规则引擎 + AI 层 + UI 逻辑
├── vendor/
│   ├── xlsx.full.min.js    # SheetJS — Excel 解析
│   ├── mammoth.browser.min.js  # mammoth.js — Word 解析
│   ├── pdf.min.js          # pdf.js — PDF 解析
│   └── pdf.worker.min.js   # pdf.js Worker
├── sample/
│   └── 应收账款审计底稿+教学样板.xlsx  # 内置示例底稿
├── test.js                 # Node.js 规则引擎自测脚本
└── README.md
```

---

## 运行自测（Node.js）

```bash
cd audit-checker
npm install xlsx
node test.js
```

自测脚本会：
1. 读入 `sample/应收账款审计底稿+教学样板.xlsx`，验证规则引擎零误报
2. 在内存中构造一份"已改坏"的副本（某单元格 +999999 偏差），验证规则引擎能精确定位

---

## 实现说明

本工具在参考实现的基础上做了以下扩展（详见 `app.js`）：

1. **规则引擎（A-H 共 8 条）**：原样复用参考实现，未改动任何判定逻辑
2. **AI 层 — `buildDualPrompt`**：新增双输入符合性比对，输出 `{conformance, findings}` JSON
3. **AI 层 — `buildSinglePrompt`**：无甲方要求时的单输入实质性复核
4. **AI 层 — `parseConformanceResponse`**：兼容容错解析（去 fence、截取 `{…}`、JSON.parse 失败给可读报错）
5. **直连 CORS 处理**：捕获 TypeError 网络错误，设 `isCors` 标志，UI 显示明确提示与降级建议
6. **手动模式**：将 `system` + `user` 格式化为可直接粘贴的提示词，附使用说明
7. **符合性矩阵**：对照表格，状态色块（满足=绿、部分=黄、缺失/不符=红）
8. **第三方库**：全部自托管到 `vendor/`，不依赖境外 CDN
9. **字体**：标题用 Songti SC/SimSun 衬线字，正文用 system-ui/PingFang SC，数据用等宽字体；不依赖 Google Fonts
10. **严重度标签**：CSS 印章质感（等宽字体 + 边框 + 微旋转 + 半透明背景）
