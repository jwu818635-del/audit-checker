/* 审计底稿自查器 — 核心逻辑
 * 规则引擎（确定性）+ AI 符合性复核（双输入：底稿 + 甲方要求）
 * 纯前端，可部署到 GitHub Pages。亦可在 Node 下单测规则引擎。
 *
 * 规则引擎 runRules() 原样复用经测试的参考实现，判定逻辑未作任何修改。
 */

// ─── 配置 ──────────────────────────────────────────────────────────────────────

const DEFAULT_CONFIG = {
  tolerance: 0.01,
  coverageThreshold: 0.7,
  ai: {
    enabled: true,
    baseUrl: 'https://api.deepseek.com/v1',
    model: 'deepseek-chat',
    key: ''
  }
};

const SEV = { HIGH: '高', MID: '中', LOW: '低' };
const SEV_RANK = { '高': 0, '中': 1, '低': 2 };

// ─── 工具函数 ──────────────────────────────────────────────────────────────────

function _XLSX() {
  if (typeof XLSX !== 'undefined') return XLSX;
  if (typeof global !== 'undefined' && global.XLSX) return global.XLSX;
  throw new Error('未找到 SheetJS (XLSX)');
}
const txt = (cell) => {
  if (cell == null) return '';
  const v = cell.w != null ? cell.w : (cell.v != null ? cell.v : '');
  return String(v).trim();
};
const numOf = (cell) => (cell && typeof cell.v === 'number') ? cell.v : null;
const isErr = (cell) => cell && cell.t === 'e';

// ─── 1. 解析工作簿为模型（UNCHANGED from reference）─────────────────────────────

function extractModel(wb) {
  const X = _XLSX();
  const model = [];
  wb.SheetNames.forEach((name) => {
    const ws = wb.Sheets[name];
    if (!ws || !ws['!ref']) { model.push({ name, rows: [] }); return; }
    const range = X.utils.decode_range(ws['!ref']);
    const rows = [];
    for (let r = range.s.r; r <= range.e.r; r++) {
      const row = [];
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = X.utils.encode_cell({ r, c });
        const cell = ws[addr];
        row.push(cell ? { v: cell.v, w: cell.w, t: cell.t, f: cell.f, addr } : null);
      }
      rows.push(row);
    }
    model.push({ name, rows });
  });
  return model;
}

// ─── 2. 规则引擎（UNCHANGED from reference）─────────────────────────────────────

function runRules(model, config = DEFAULT_CONFIG) {
  const cfg = Object.assign({}, DEFAULT_CONFIG, config);
  const tol = cfg.tolerance;
  const findings = [];
  let seq = 0;
  const push = (f) => findings.push(Object.assign({ id: 'R' + (++seq), source: 'rule' }, f));
  const safe = (fn) => { try { fn(); } catch (e) { /* 某张表结构不符则跳过该检查 */ } };

  // A. 公式 / 单元格错误
  safe(() => model.forEach((s) => s.rows.forEach((row) => row.forEach((cell) => {
    if (isErr(cell)) push({
      severity: SEV.HIGH, category: '公式错误', sheet: s.name, loc: cell.addr,
      title: '单元格存在公式错误', detail: `${s.name}!${cell.addr} 返回 ${txt(cell) || '#ERR'}`,
      suggestion: '检查引用是否失效、除数是否为零、函数名是否拼写正确。'
    });
  }))));

  // B. 勾稽校验栏 ≠ 0
  safe(() => model.forEach((s) => s.rows.forEach((row) => {
    const hasCheck = row.some((c) => /校验|勾稽/.test(txt(c)));
    if (!hasCheck) return;
    row.forEach((c) => {
      const n = numOf(c);
      if (n != null && Math.abs(n) > tol) push({
        severity: SEV.HIGH, category: '勾稽校验', sheet: s.name, loc: c.addr,
        title: '勾稽校验未通过', detail: `${s.name}!${c.addr} 校验值为 ${fmt(n)}，应为 0`,
        suggestion: '核对该校验栏两端的数据来源，定位差异科目或漏记/重记项。',
        amount: Math.abs(n)
      });
    });
  })));

  // C. 合计行交叉验算
  safe(() => model.forEach((s) => {
    s.rows.forEach((row, ri) => {
      const isTotal = row.some((c) => /^合\s*计$/.test(txt(c)) || txt(c) === '小计');
      if (!isTotal) return;
      row.forEach((c, ci) => {
        const stated = numOf(c);
        if (stated == null) return;
        let sum = 0, cnt = 0;
        for (let r = ri - 1; r >= 0; r--) {
          const up = s.rows[r] && s.rows[r][ci];
          const upTxt = s.rows[r] ? s.rows[r].map(txt).join('') : '';
          if (/合\s*计|小计/.test(upTxt)) break;
          const n = numOf(up);
          if (n == null) { if (cnt > 0) break; else continue; }
          sum += n; cnt++;
        }
        if (cnt >= 2 && Math.abs(sum - stated) > tol) push({
          severity: SEV.MID, category: '合计校验', sheet: s.name, loc: c.addr,
          title: '合计与明细不符', detail: `${s.name}!${c.addr} 合计 ${fmt(stated)}，明细累加 ${fmt(sum)}，差异 ${fmt(stated - sum)}`,
          suggestion: '检查是否漏行、串行或手工改数未更新合计公式。',
          amount: Math.abs(stated - sum)
        });
      });
    });
  }));

  // D. 调整分录借贷平衡
  safe(() => model.forEach((s) => {
    s.rows.forEach((row, ri) => {
      const ci借 = row.findIndex((c) => /借\s*方/.test(txt(c)));
      const ci贷 = row.findIndex((c) => /贷\s*方/.test(txt(c)));
      if (ci借 < 0 || ci贷 < 0) return;
      let d = 0, cr = 0, rows = 0;
      for (let r = ri + 1; r < s.rows.length; r++) {
        const rowTxt = s.rows[r].map(txt).join('');
        if (/结\s*论|合\s*计|说明/.test(rowTxt)) break;
        const nd = numOf(s.rows[r][ci借]); const nc = numOf(s.rows[r][ci贷]);
        if (nd == null && nc == null && rowTxt === '') break;
        if (nd) d += nd; if (nc) cr += nc; rows++;
      }
      if (rows > 0 && Math.abs(d - cr) > tol) push({
        severity: SEV.HIGH, category: '借贷平衡', sheet: s.name, loc: `第${ri + 2}行起`,
        title: '调整分录借贷不平', detail: `借方合计 ${fmt(d)}，贷方合计 ${fmt(cr)}，差额 ${fmt(d - cr)}`,
        suggestion: '调整分录必须借贷相等，检查是否漏挂对方科目或金额录错。',
        amount: Math.abs(d - cr)
      });
    });
  }));

  // E. 函证覆盖率不足
  safe(() => model.forEach((s) => s.rows.forEach((row) => {
    const idx = row.findIndex((c) => /覆盖率/.test(txt(c)));
    if (idx < 0) return;
    for (let c = 0; c < row.length; c++) {
      const n = numOf(row[c]);
      if (n != null && n > 0 && n <= 1.5) {
        if (n < cfg.coverageThreshold) push({
          severity: SEV.MID, category: '函证程序', sheet: s.name, loc: row[c].addr,
          title: '函证覆盖率偏低', detail: `覆盖率 ${(n * 100).toFixed(1)}%，低于阈值 ${(cfg.coverageThreshold * 100).toFixed(0)}%`,
          suggestion: '扩大函证样本或对未函证大额余额追加替代程序。'
        });
        break;
      }
    }
  })));

  // F. 未回函却未执行替代程序
  safe(() => model.forEach((s) => {
    if (!/函证/.test(s.name)) return;
    let hr = -1, cRet = -1, cAlt = -1;
    s.rows.forEach((row, ri) => {
      if (hr >= 0) return;
      const r = row.map(txt);
      const iRet = r.findIndex((t) => /回函日期/.test(t));
      const iAlt = r.findIndex((t) => /替代程序/.test(t));
      if (iRet >= 0 && iAlt >= 0) { hr = ri; cRet = iRet; cAlt = iAlt; }
    });
    if (hr < 0) return;
    for (let r = hr + 1; r < s.rows.length; r++) {
      const row = s.rows[r];
      const name = txt(row[0]);
      if (!name || /合\s*计|覆盖率|结论|说明/.test(row.map(txt).join(''))) break;
      const ret = txt(row[cRet]); const alt = txt(row[cAlt]);
      const noReturn = ret === '' || /未回函/.test(ret);
      const noAlt = alt === '' || alt === '—' || alt === '-';
      if (noReturn && noAlt) push({
        severity: SEV.MID, category: '函证程序', sheet: s.name, loc: `${s.name}!行${r + 1}`,
        title: '未回函且未执行替代程序', detail: `「${name}」未取得回函，亦无替代审计程序记录`,
        suggestion: '对未回函项目必须执行替代程序（检查回款、发货单据等）以验证存在性。'
      });
    }
  }));

  // G. 审计程序表未标记执行（聚合为一条提示）
  safe(() => model.forEach((s) => {
    if (!/程序/.test(s.name)) return;
    let hr = -1, cExec = -1;
    s.rows.forEach((row, ri) => {
      if (hr >= 0) return;
      const i = row.map(txt).findIndex((t) => /是否执行/.test(t));
      if (i >= 0) { hr = ri; cExec = i; }
    });
    if (hr < 0) return;
    let pending = 0;
    for (let r = hr + 1; r < s.rows.length; r++) {
      const row = s.rows[r];
      if (/^\d+$/.test(txt(row[0]))) {
        const e = txt(row[cExec]);
        if (e === '' || e === '□') pending++;
      }
    }
    if (pending > 0) push({
      severity: SEV.LOW, category: '底稿完整性', sheet: s.name, loc: s.name,
      title: '审计程序尚未标记执行', detail: `程序表中有 ${pending} 条程序未填写执行人/执行状态`,
      suggestion: '逐条复核后标记是否执行并签署执行人，形成完整审计轨迹。'
    });
  }));

  // H. 索引引用的底稿是否缺失
  safe(() => {
    const idxRe = /^Z\d+(?:-[0-9A-Za-z]+)?$/;
    const refs = new Set();
    model.forEach((s) => s.rows.forEach((row) => row.forEach((c) => {
      const t = txt(c);
      if (idxRe.test(t)) refs.add(t);
    })));
    const names = model.map((s) => s.name);
    refs.forEach((tok) => {
      const exists = names.some((n) => new RegExp('(^|[^-0-9A-Za-z])' + tok.replace(/[-]/g, '\\-') + '([^-0-9A-Za-z]|$)').test(n));
      if (!exists) push({
        severity: SEV.MID, category: '底稿完整性', sheet: '索引', loc: tok,
        title: '索引引用的底稿缺失', detail: `索引/程序表引用了 ${tok}，但工作簿中找不到对应工作表`,
        suggestion: '补齐该索引底稿，或更正索引引用。'
      });
    });
  });

  findings.sort((a, b) => SEV_RANK[a.severity] - SEV_RANK[b.severity]);
  return findings;
}

function fmt(n) {
  if (typeof n !== 'number') return String(n);
  return n.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function fmtAmount(n) {
  if (typeof n !== 'number') return String(n);
  if (n < 0) return `(${Math.abs(n).toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })})`;
  return n.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function hashStr(s) {
  let h = 0;
  for (let i = 0; i < s.length; i++) h = (Math.imul(31, h) + s.charCodeAt(i)) | 0;
  return (h >>> 0).toString(16);
}

function parseMaterialityInput(val) {
  const s = String(val || '').replace(/,/g, '').trim();
  const n = parseFloat(s);
  return (isNaN(n) || n <= 0) ? null : n;
}

function getMaterialityValues() {
  const matEl = document.getElementById('input-materiality');
  const perfEl = document.getElementById('input-perf-materiality');
  if (!matEl) return { level: null, perf: null };
  let level = parseMaterialityInput(matEl.value);
  let perf = parseMaterialityInput(perfEl ? perfEl.value : '');
  if (level && !perf) perf = Math.round(level * 0.75 * 100) / 100;
  if (perf && !level) level = Math.round(perf / 0.75 * 100) / 100;
  return { level, perf };
}

function saveMaterialityToStorage() {
  try {
    const matEl = document.getElementById('input-materiality');
    const perfEl = document.getElementById('input-perf-materiality');
    localStorage.setItem('audit_materiality', JSON.stringify({
      level: matEl ? matEl.value : '',
      perf: perfEl ? perfEl.value : ''
    }));
  } catch(e) {}
}

function loadMaterialityFromStorage() {
  try {
    const obj = JSON.parse(localStorage.getItem('audit_materiality') || '{}');
    const matEl = document.getElementById('input-materiality');
    const perfEl = document.getElementById('input-perf-materiality');
    if (matEl && obj.level) matEl.value = obj.level;
    if (perfEl && obj.perf) perfEl.value = obj.perf;
  } catch(e) {}
}

// ─── 3. AI 复核层 ──────────────────────────────────────────────────────────────

function serializeForAI(model, maxRowsPerSheet = 60, maxChars = 9000) {
  const parts = [];
  model.forEach((s) => {
    parts.push(`## 工作表：${s.name}`);
    let n = 0;
    for (const row of s.rows) {
      const line = row.map(txt);
      if (line.every((x) => x === '')) continue;
      parts.push(line.join('\t').replace(/\t+$/g, ''));
      if (++n >= maxRowsPerSheet) { parts.push('…(本表后续行略)'); break; }
    }
    parts.push('');
  });
  let out = parts.join('\n');
  if (out.length > maxChars) out = out.slice(0, maxChars) + '\n…(底稿内容过长已截断)';
  return out;
}

// 双输入符合性比对提示词（底稿 + 甲方要求，可选知识库注入）
function buildDualPrompt(model, requirementsText, ruleFindings, subjects = []) {
  const sheetText = serializeForAI(model);
  const ruleSummary = ruleFindings.length > 0
    ? ruleFindings.map((f) => `- [${f.severity}] ${f.category}｜${f.loc}｜${f.title}`).join('\n')
    : '（规则引擎未发现机械性问题）';
  const reqText = requirementsText.length > 3000
    ? requirementsText.slice(0, 3000) + '\n…（要求文字过长，已取前3000字）'
    : requirementsText;
  const knowledgeSection = buildKnowledgeSection(subjects);

  const system = `你是一名资深审计项目复核合伙人，精通中国注册会计师审计准则（第1101、1201、1301、1401、1501、1502、1601号等）。
你的任务：① 对照甲方/委托方的书面要求，逐条核查审计工作底稿的符合性；② 若提供了准则标准标尺，对照逐项判断底稿覆盖情况；③ 补充规则引擎识别不到的实质性和逻辑性问题。`;

  const user = `【甲方/委托方要求原文】
${reqText}
${knowledgeSection ? '\n' + knowledgeSection + '\n' : ''}
【规则引擎已发现的机械性问题（勿重复，仅供参考）】
${ruleSummary}

【底稿内容（制表符分隔，## 后为工作表名）】
${sheetText}

【任务说明】
1. 将"甲方要求"拆解成若干具体检查项，逐条在底稿中寻找对应证据，判定符合状态。
2. 若提供了"本科目准则标准要求"，**对照标准标尺，逐项判断底稿是否覆盖了应有的认定与必备程序；缺失或薄弱的，在 conformance 中以 status=缺失/部分满足 的条目输出**。
3. 补充规则引擎未覆盖的实质性/逻辑性问题，尤其关注：
   - 审计认定（存在、完整性、权利义务、计价分摊、截止、列报）是否都有程序覆盖
   - 审计结论是否有底稿证据支撑，有无"结论与证据脱节"
   - 会计估计（坏账准备比例、账龄划分等）是否合理、前后一贯
   - 截止测试、关联方交易、列报披露等易遗漏事项
   - 数据是否存在异常或反常识之处

【输出格式（严格遵守）】
只输出以下 JSON，禁止任何解释文字或 markdown 代码块标记，字段必须完整：

{
  "conformance": [
    {
      "requirement": "要求原文摘要（≤60字）",
      "status": "满足|部分满足|缺失|不符",
      "evidence": "底稿中对应的位置或证据",
      "gap": "差在哪里（status为满足时留空）",
      "suggestion": "如何补足（status为满足时留空）"
    }
  ],
  "findings": [
    {
      "severity": "高|中|低",
      "category": "认定覆盖|结论支撑|计价合理性|截止|列报|其他",
      "location": "涉及的工作表/项目",
      "issue": "问题描述",
      "suggestion": "改进建议"
    }
  ]
}`;

  return { system, user };
}

// 单输入提示词（无甲方要求时的实质性复核，可选知识库注入）
function buildSinglePrompt(model, ruleFindings, subjects = []) {
  const sheetText = serializeForAI(model);
  const ruleSummary = ruleFindings.length > 0
    ? ruleFindings.map((f) => `- [${f.severity}] ${f.category}｜${f.loc}｜${f.title}`).join('\n')
    : '（规则引擎未发现机械性问题）';
  const knowledgeSection = buildKnowledgeSection(subjects);

  const system = `你是一名资深审计项目复核合伙人，精通中国注册会计师审计准则。你的任务是复核审计工作底稿，找出"实质性、逻辑性"问题——即规则引擎无法用公式发现的问题。若提供了准则标准标尺，请对照判断底稿覆盖情况。`;

  const user = `${knowledgeSection ? knowledgeSection + '\n\n' : ''}【规则引擎已发现的机械性问题（请勿重复）】
${ruleSummary}

【底稿内容】
${sheetText}

请重点从以下角度审视：
1. 审计认定是否被程序完整覆盖（存在、完整性、权利义务、计价分摊、截止、列报）
2. 若提供了"本科目准则标准要求"，**对照标准标尺，逐项判断底稿是否覆盖了应有的认定与必备程序；缺失或薄弱的，作为 conformance 中 status=缺失/部分满足 的条目输出**
3. 审计结论是否有底稿证据支撑，有无"结论与证据脱节"
4. 会计估计（坏账准备比例、账龄划分）是否合理、是否一贯
5. 截止、关联方、列报披露等易遗漏事项
6. 数据本身是否存在异常或反常识之处

【输出格式（严格遵守）】
只输出以下 JSON，禁止任何解释文字或 markdown 代码块标记：

{
  "conformance": [],
  "findings": [
    {
      "severity": "高|中|低",
      "category": "认定覆盖|结论支撑|计价合理性|截止|列报|其他",
      "location": "涉及的工作表/项目",
      "issue": "问题描述",
      "suggestion": "改进建议"
    }
  ]
}

若未发现实质性问题，findings 为 []。`;

  return { system, user };
}

// 解析 AI 返回的 {conformance, findings} JSON
function parseConformanceResponse(content) {
  let s = content.trim();
  s = s.replace(/^```(?:json)?\s*/im, '').replace(/\s*```\s*$/m, '').trim();
  const a = s.indexOf('{');
  const b = s.lastIndexOf('}');
  if (a >= 0 && b > a) s = s.slice(a, b + 1);
  let obj;
  try {
    obj = JSON.parse(s);
  } catch (e) {
    throw new Error('无法解析 AI 返回的 JSON：' + e.message);
  }
  const conformance = Array.isArray(obj.conformance) ? obj.conformance : [];
  const rawFindings = Array.isArray(obj.findings) ? obj.findings : [];
  let seq = 0;
  const findings = rawFindings.map((f) => ({
    id: 'A' + (++seq), source: 'ai',
    severity: ['高', '中', '低'].includes(f.severity) ? f.severity : '中',
    category: f.category || '其他',
    sheet: f.location || '', loc: f.location || '',
    title: f.issue || '（未命名问题）',
    detail: f.issue || '',
    suggestion: f.suggestion || ''
  }));
  return { conformance, findings };
}

// 直连模式 API 调用
async function callAIDual(model, requirementsText, ruleFindings, cfg, subjects = []) {
  const { system, user } = requirementsText
    ? buildDualPrompt(model, requirementsText, ruleFindings, subjects)
    : buildSinglePrompt(model, ruleFindings, subjects);
  const url = cfg.ai.baseUrl.replace(/\/$/, '') + '/chat/completions';
  let resp;
  try {
    resp = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'Authorization': 'Bearer ' + cfg.ai.key },
      body: JSON.stringify({
        model: cfg.ai.model,
        messages: [{ role: 'system', content: system }, { role: 'user', content: user }],
        temperature: 0.2, stream: false
      })
    });
  } catch (err) {
    const corsErr = new Error('网络请求失败（可能是 CORS 限制）：' + err.message);
    corsErr.isCors = true;
    throw corsErr;
  }
  if (!resp.ok) throw new Error('API 返回 ' + resp.status + '：' + (await resp.text().catch(() => '')).slice(0, 200));
  const data = await resp.json();
  const content = data.choices?.[0]?.message?.content || '';
  return parseConformanceResponse(content);
}

// ─── 知识库相关函数（AUDIT_KNOWLEDGE 存在时激活）─────────────────────────────

// 宽松匹配：paper 关键词是否出现在全文 allText 中
// 策略：① 全串匹配 ② 按 /、 分割后分别匹配 ③ 2-char 中文 bigram 匹配
function _paperFound(paper, allText) {
  if (!paper || !allText) return false;
  if (allText.includes(paper)) return true;
  const parts = paper.split(/[\/、]/);
  if (parts.some(p => p.length >= 2 && allText.includes(p))) return true;
  const bigrams = [];
  for (let i = 0; i < paper.length - 1; i++) {
    if (/[一-鿿]/.test(paper[i]) && /[一-鿿]/.test(paper[i + 1])) {
      bigrams.push(paper.slice(i, i + 2));
    }
  }
  return bigrams.length > 0 && bigrams.some(bg => allText.includes(bg));
}

// 从底稿 model 中自动识别涉及的科目
function detectSubjects(model) {
  const KB = (typeof AUDIT_KNOWLEDGE !== 'undefined') ? AUDIT_KNOWLEDGE
    : (typeof global !== 'undefined' && global.AUDIT_KNOWLEDGE) ? global.AUDIT_KNOWLEDGE : null;
  if (!KB) return [];

  const allText = model.map(s =>
    s.name + '\n' + s.rows.map(r => r.map(c => c ? (c.w || c.v || '') : '').join(' ')).join('\n')
  ).join('\n');

  return Object.keys(KB).filter(subj => {
    const entry = KB[subj];
    const aliases = entry.aliases || [subj];
    return aliases.some(a => allText.includes(a));
  });
}

// Rule K：对已识别科目检查必备底稿是否存在（确定性，宽松匹配）
function runKnowledgeRules(model, subjects) {
  const KB = (typeof AUDIT_KNOWLEDGE !== 'undefined') ? AUDIT_KNOWLEDGE
    : (typeof global !== 'undefined' && global.AUDIT_KNOWLEDGE) ? global.AUDIT_KNOWLEDGE : null;
  if (!KB || !subjects || subjects.length === 0) return [];

  const allText = model.map(s =>
    s.name + '\n' + s.rows.map(r => r.map(c => c ? (c.w || c.v || '') : '').join(' ')).join('\n')
  ).join('\n');

  const findings = [];
  let seq = 0;
  subjects.forEach(subj => {
    const entry = KB[subj];
    if (!entry || !Array.isArray(entry.requiredPapers)) return;
    entry.requiredPapers.forEach(paper => {
      if (!_paperFound(paper, allText)) {
        findings.push({
          id: 'K' + (++seq), source: 'rule',
          severity: '中',
          category: '必备底稿',
          sheet: '', loc: subj,
          title: `未发现"${paper}"相关底稿，请确认`,
          detail: `科目【${subj}】通常应有"${paper}"，但底稿中未找到相关内容，请检查是否遗漏或命名不同。`,
          suggestion: `补充或核实"${paper}"底稿，确保完整性认定得到覆盖。`
        });
      }
    });
  });
  return findings;
}

// 将命中科目的知识库内容格式化为提示词注入段落
function buildKnowledgeSection(subjects) {
  const KB = (typeof AUDIT_KNOWLEDGE !== 'undefined') ? AUDIT_KNOWLEDGE
    : (typeof global !== 'undefined' && global.AUDIT_KNOWLEDGE) ? global.AUDIT_KNOWLEDGE : null;
  if (!KB || !subjects || subjects.length === 0) return '';

  const lines = [];
  subjects.forEach(subj => {
    const e = KB[subj];
    if (!e) return;
    lines.push(`【本科目准则标准要求（用作复核标尺）】`);
    lines.push(`科目：${subj}`);
    if (e.focusAssertions && e.focusAssertions.length) {
      lines.push(`重点认定：${e.focusAssertions.join('、')}`);
    }
    if (e.keyPrograms && e.keyPrograms.length) {
      lines.push(`应覆盖的关键程序：`);
      e.keyPrograms.forEach(kp => lines.push(`  - ${kp.p}（对应：${kp.a}）`));
    }
    if (e.requiredPapers && e.requiredPapers.length) {
      lines.push(`通常应具备的底稿：${e.requiredPapers.join('、')}`);
    }
    if (e.estimates && e.estimates.length) {
      lines.push(`涉及的会计估计：${e.estimates.join('、')}`);
    }
    if (e.commonDefects && e.commonDefects.length) {
      lines.push(`需警惕的常见缺陷：${e.commonDefects.join('、')}`);
    }
    lines.push('（准则编号以现行有效版本为准）');
    lines.push('');
  });
  return lines.join('\n').trim();
}

// ─── Feature 2: 底稿位置定位 ───────────────────────────────────────────────────

function parseCellLoc(f) {
  const loc = (f.loc || '').trim();
  const sheetName = f.sheet || '';
  if (!sheetName || !loc) return null;
  if (/^[A-Z]+\d+$/i.test(loc)) return { sheetName, cellAddr: loc.toUpperCase() };
  return null;
}

function extractCellContext(model, sheetName, cellAddr) {
  if (!model || !sheetName || !cellAddr) return null;
  const X = (typeof XLSX !== 'undefined') ? XLSX : null;
  if (!X) return null;
  const sheet = model.find(s => s.name === sheetName);
  if (!sheet || !sheet.rows.length) return null;
  let decoded;
  try { decoded = X.utils.decode_cell(cellAddr); } catch(e) { return null; }
  const targetR = decoded.r, targetC = decoded.c;
  const startRow = Math.max(0, targetR - 2);
  const endRow = Math.min(sheet.rows.length - 1, targetR + 2);
  let maxCol = 0;
  for (let r = startRow; r <= endRow; r++) {
    const row = sheet.rows[r];
    if (row) maxCol = Math.max(maxCol, row.length - 1);
  }
  maxCol = Math.min(maxCol, 12);
  const contextRows = [];
  for (let r = startRow; r <= endRow; r++) {
    const row = sheet.rows[r] || [];
    const cells = [];
    for (let c = 0; c <= maxCol; c++) cells.push(row[c] || null);
    contextRows.push({ rowIndex: r, isTarget: r === targetR, cells });
  }
  return { contextRows, targetR, targetC };
}

function renderCellContextHTML(ctx, targetAddr) {
  let html = `<div class="ctx-header">底稿定位：<code>${esc(targetAddr)}</code>（目标行 ± 2 行）</div>`;
  html += '<div class="ctx-scroll"><table class="ctx-table"><tbody>';
  ctx.contextRows.forEach(row => {
    html += `<tr${row.isTarget ? ' class="ctx-row-target"' : ''}>`;
    html += `<td class="ctx-row-num">${row.rowIndex + 1}</td>`;
    row.cells.forEach((cell, ci) => {
      const isTgt = row.isTarget && ci === ctx.targetC;
      const val = cell ? (cell.w != null ? cell.w : (cell.v != null ? String(cell.v) : '')) : '';
      html += `<td class="ctx-cell${isTgt ? ' ctx-cell-target' : ''}">${esc(val)}</td>`;
    });
    html += '</tr>';
  });
  html += '</tbody></table></div>';
  return html;
}

// ─── Feature 3: 认定覆盖矩阵 ───────────────────────────────────────────────────

// 经过整理的"特征性程序词"：在程序描述文本中出现即代表对应审计动作真实存在。
// 顺序：越靠前越具体、越有辨别力。
const _PROC_TERMS = [
  // 完整性专属（逆向方向）
  '逆查', '反向追查', '未入账负债', '未入账发票', '未入账', '漏记', '双向测试', '完整性测试',
  // 顺向 / 存在
  '顺查', '正向追查',
  // 函证体系
  '函证控制表', '银行函证', '函证', '回函', '替代程序',
  // 截止
  '截止测试',
  // 存货监盘
  '监盘', '盘点', '盘查', '库存现金盘点',
  // 账龄与计价
  '账龄分析', '账龄', '预期信用损失', '坏账准备', '单项减值',
  // 余额调节 / 货币资金
  '银行存款余额调节表', '余额调节', '受限货币', '汇兑损益',
  // 固定资产 / 无形资产
  '折旧', '减值测试', '资本化', '转固', '摊销',
  // 投资
  '权益法', '公允价值',
  // 税务
  '纳税调整', '递延所得税', '视同销售', '留抵',
  // 关联方
  '关联方清单', '关联交易', '定价公允', '资金占用',
  // 权益
  '验资', '工商', '利润分配', '股东会决议', '董事会决议',
  // 应付 / 负债完整性
  '后续付款', '暂估入账',
  // 期后 / 持续经营
  '期后事项', '持续经营', '或有事项', '律师函',
  // 薪酬
  '个税申报', '社保缴纳',
];

// 完整性认定——强/弱证据分级（不依赖 bigram，要求字面出现）
const _COMPLETENESS_STRONG = ['逆查', '未入账', '未入账负债', '未入账发票', '漏记', '双向测试', '完整性测试', '后续付款', '反向'];
const _COMPLETENESS_WEAK   = ['截止测试', '截止', '监盘', '盘点'];

function _assessCompletenessDepth(allText) {
  if (_COMPLETENESS_STRONG.some(t => allText.includes(t))) return 'strong';
  if (_COMPLETENESS_WEAK.some(t => allText.includes(t))) return 'weak';
  return 'none';
}

// 从程序文本中提取最具辨识力的特征词数组（严格字面匹配，不用 bigram）
function _extractDistinctiveTerms(programText) {
  // 去掉括号注释
  const s = programText.replace(/（[^）]*）/g, '').replace(/\([^)]*\)/g, '').trim();
  const found = _PROC_TERMS.filter(t => s.includes(t));
  if (found.length > 0) return found;
  // 兜底：取第一个标点前的前8字（仍用严格匹配）
  const idx = s.search(/[，。；：、]/);
  const seg = (idx > 2 ? s.slice(0, idx) : s).slice(0, 8).trim();
  return seg.length >= 2 ? [seg] : [];
}

// KB 中 focusAssertions 用全称（"权利和义务"/"计价和分摊"），
// keyPrograms[].a 用缩写（"权利义务"/"计价"）——需双向匹配
function _normAssert(a) {
  return a.replace('权利和义务', '权利义务').replace('计价和分摊', '计价');
}

function computeAssertionCoverage(entry, allText, aiConformance) {
  const result = {};

  // 必备底稿命中情况（用宽松 bigram，保留原逻辑，底稿名比程序文本更稳定）
  const foundPapers = (entry.requiredPapers || []).filter(p => _paperFound(p, allText));
  const paperRatio  = (entry.requiredPapers || []).length > 0
    ? foundPapers.length / entry.requiredPapers.length : 0;

  (entry.focusAssertions || []).forEach(assertion => {
    const assertionNorm = _normAssert(assertion);
    // 精确匹配：a 字段中至少一个 token 与认定（或其缩写）相同
    const exactPrograms = (entry.keyPrograms || []).filter(kp =>
      kp.a.split(/[\/、]/).map(a => a.trim()).some(a => a === assertion || a === assertionNorm)
    );

    if (exactPrograms.length === 0) {
      // 知识库中无专门针对该认定的程序——无法判定
      result[assertion] = 'unknown';
      return;
    }

    // 逐条程序做严格字面匹配
    let evidenceCount = 0;
    exactPrograms.forEach(kp => {
      const terms = _extractDistinctiveTerms(kp.p);
      if (terms.some(t => allText.includes(t))) evidenceCount++;
    });
    const evidenceRatio = evidenceCount / exactPrograms.length;

    // ── 完整性认定：特殊双向规则 ──────────────────────────────────────────────
    if (assertion === '完整性' || assertion === '发生') {
      const depth = _assessCompletenessDepth(allText);
      if (depth === 'strong' && evidenceRatio >= 0.5 && paperRatio >= 0.3) {
        result[assertion] = 'green';
      } else if (depth !== 'none' || evidenceRatio > 0) {
        // 有截止测试/顺查等弱迹象，但缺乏逆向专门程序
        result[assertion] = 'yellow';
      } else {
        result[assertion] = 'red';
      }
      return;
    }

    // ── 普通认定：保守三档 ─────────────────────────────────────────────────────
    // 绿：>= 半数程序的特征词字面可见 AND 至少30%必备底稿可见
    if (evidenceRatio >= 0.5 && paperRatio >= 0.3) {
      result[assertion] = 'green';
    } else if (evidenceRatio > 0 || paperRatio > 0) {
      // 有部分证据但不足
      result[assertion] = 'yellow';
    } else {
      result[assertion] = 'red';
    }
  });

  // AI 结果修正颜色（只降不升：AI 说缺失/不符→红，部分满足→最高黄）
  (aiConformance || []).forEach(item => {
    const reqText = (item.requirement || '') + ' ' + (item.gap || '');
    (entry.focusAssertions || []).forEach(a => {
      if (!reqText.includes(a)) return;
      if (item.status === '缺失' || item.status === '不符') result[a] = 'red';
      else if (item.status === '部分满足' && result[a] === 'green') result[a] = 'yellow';
    });
  });
  return result;
}

function renderAssertionMatrices() {
  const section = document.getElementById('assertion-matrix-section');
  const container = document.getElementById('assertion-matrix-list');
  if (!section || !container) return;
  const KB = (typeof AUDIT_KNOWLEDGE !== 'undefined') ? AUDIT_KNOWLEDGE : null;
  if (!KB || !_model || !_detectedSubjects || _detectedSubjects.length === 0) {
    section.hidden = true; return;
  }
  const activeSubjects = getActiveSubjects();
  if (activeSubjects.length === 0) { section.hidden = true; return; }

  const allText = _model.map(s =>
    s.name + '\n' + s.rows.map(r => r.map(c => c ? (c.w || c.v || '') : '').join(' ')).join('\n')
  ).join('\n');
  const aiConformance = _aiResult ? (_aiResult.conformance || []) : [];

  container.innerHTML = '';
  activeSubjects.forEach(subj => {
    const entry = KB[subj];
    if (!entry || !entry.focusAssertions || entry.focusAssertions.length === 0) return;
    const coverage = computeAssertionCoverage(entry, allText, aiConformance);
    const assertions = entry.focusAssertions;
    const greenN   = assertions.filter(a => coverage[a] === 'green').length;
    const yellowN  = assertions.filter(a => coverage[a] === 'yellow').length;
    const redN     = assertions.filter(a => coverage[a] === 'red').length;
    const unknownN = assertions.filter(a => coverage[a] === 'unknown').length;

    let cells = '';
    assertions.forEach(a => {
      const state = coverage[a] || 'unknown';
      const cls   = { green: 'am-green', yellow: 'am-yellow', red: 'am-red', unknown: 'am-unknown' }[state];
      const label = { green: '已覆盖', yellow: '薄弱', red: '缺失', unknown: '无法判定' }[state];
      const clickable = (state === 'red' || state === 'yellow') ? ' am-clickable' : '';
      cells += `<div class="am-cell ${cls}${clickable}" title="${esc(a)}：${esc(label)}（点击跳转问题清单）">
        <div class="am-assertion-name">${esc(a)}</div>
        <div class="am-state">${esc(label)}</div>
      </div>`;
    });

    const summaryParts = [];
    if (greenN)   summaryParts.push(`${greenN} 项已覆盖`);
    if (yellowN)  summaryParts.push(`${yellowN} 项薄弱`);
    if (redN)     summaryParts.push(`${redN} 项缺失`);
    if (unknownN) summaryParts.push(`${unknownN} 项无法判定（知识库无对应程序）`);
    const unknownNote = unknownN > 0
      ? `<span class="am-unknown-note">灰色=底稿中无对应程序定义，不代表已覆盖</span>` : '';

    const div = document.createElement('div');
    div.className = 'am-subject-block';
    div.innerHTML = `
      <div class="am-subj-header">
        <span class="am-subj-name">${esc(subj)}</span>
        <span class="am-subj-stats">
          <span class="am-stat-green">${greenN} 已覆盖</span>
          <span class="am-stat-sep">·</span>
          <span class="am-stat-yellow">${yellowN} 薄弱</span>
          <span class="am-stat-sep">·</span>
          <span class="am-stat-red">${redN} 缺失</span>
          ${unknownN ? `<span class="am-stat-sep">·</span><span class="am-stat-unknown">${unknownN} 无法判定</span>` : ''}
        </span>
      </div>
      <div class="am-cells">${cells}</div>
      <div class="am-summary">本科目 ${assertions.length} 项认定中，${summaryParts.join('、')}。${unknownNote}</div>
    `;
    div.querySelectorAll('.am-clickable').forEach(cell => {
      cell.addEventListener('click', () => document.getElementById('findings-section').scrollIntoView({ behavior: 'smooth' }));
    });
    container.appendChild(div);
  });
  section.hidden = container.children.length === 0;
}

// ─── Feature 4: 复核状态追踪 ───────────────────────────────────────────────────

function findingStatusKey(f) {
  const base = (_wpFileName || '') + '|' + (f.category || '') + '|' + (f.loc || '') + '|' + (f.title || '');
  return 'audit_rs_' + hashStr(base);
}

function loadFindingStatus(f) {
  try { return localStorage.getItem(findingStatusKey(f)) || 'pending'; } catch(e) { return 'pending'; }
}

function saveFindingStatus(f, status) {
  try {
    if (status === 'pending') localStorage.removeItem(findingStatusKey(f));
    else localStorage.setItem(findingStatusKey(f), status);
  } catch(e) {}
}

function updateStatusSummary() {
  const statusEl = document.getElementById('status-summary');
  if (!statusEl) return;
  const all = [..._ruleFindings, ...(_aiResult ? _aiResult.findings : [])];
  if (all.length === 0) { statusEl.innerHTML = ''; return; }
  const pending = all.filter(f => loadFindingStatus(f) === 'pending').length;
  const handled = all.filter(f => loadFindingStatus(f) === 'handled').length;
  const na = all.filter(f => loadFindingStatus(f) === 'na').length;
  statusEl.innerHTML = `待处理 <strong class="status-pending-count">${pending}</strong> · 已处理 <strong class="status-handled-count">${handled}</strong> · 不适用 <strong>${na}</strong>`;
  const extraEl = document.getElementById('summary-extra');
  if (extraEl) extraEl.hidden = false;
}

function resetAllStatuses() {
  if (!confirm('确定要重置所有问题的处理状态吗？此操作不可撤销。')) return;
  const all = [..._ruleFindings, ...(_aiResult ? _aiResult.findings : [])];
  all.forEach(f => { try { localStorage.removeItem(findingStatusKey(f)); } catch(e) {} });
  renderFindings(_ruleFindings, _aiResult ? _aiResult.findings : []);
  updateStatusSummary();
  applyFilter(document.querySelector('.filter-btn.active')?.dataset.filter || 'all');
}

// Node.js 导出（供 test.js 使用）
if (typeof module !== 'undefined' && module.exports) {
  module.exports = { extractModel, runRules, serializeForAI, buildDualPrompt, buildSinglePrompt, parseConformanceResponse, detectSubjects, runKnowledgeRules, buildKnowledgeSection, DEFAULT_CONFIG, fmt };
}

// ─── 浏览器 UI ─────────────────────────────────────────────────────────────────

if (typeof document !== 'undefined') {
  document.addEventListener('DOMContentLoaded', init);
}

// 全局状态
let _wpFile = null;
let _reqFile = null;
let _model = null;
let _ruleFindings = [];
let _aiResult = null; // { conformance, findings }
let _aiMode = 'manual'; // 'manual' | 'direct'
let _currentPrompt = null; // { system, user }
let _detectedSubjects = []; // 自动识别到的科目
let _reqText = null; // 保存最近一次解析到的甲方要求文本
let _wpFileName = null;       // 底稿文件名（用于复核状态 localStorage key）
let _materialityLevel = null; // 重要性水平（整体）
let _perfMateriality = null;  // 可容忍错报（实际执行的重要性）

function init() {
  loadSettings();
  initDropzone('drop-workpaper', 'file-workpaper', ['.xlsx'], handleWorkpaper, 'wp');
  initDropzone('drop-requirements', 'file-requirements', ['.docx', '.pdf'], handleRequirements, 'req');

  document.getElementById('btn-settings').addEventListener('click', () => {
    const p = document.getElementById('settings-panel');
    p.hidden = !p.hidden;
  });
  document.getElementById('btn-close-settings').addEventListener('click', () => {
    document.getElementById('settings-panel').hidden = true;
  });
  document.getElementById('btn-save-settings').addEventListener('click', saveSettings);

  document.getElementById('btn-mode-manual').addEventListener('click', () => setAIMode('manual'));
  document.getElementById('btn-mode-direct').addEventListener('click', () => setAIMode('direct'));

  document.getElementById('btn-run').addEventListener('click', runAnalysis);
  document.getElementById('btn-copy-prompt').addEventListener('click', copyPrompt);
  document.getElementById('btn-toggle-prompt').addEventListener('click', togglePromptPreview);
  document.getElementById('btn-parse-ai').addEventListener('click', parseAIResponse);
  document.getElementById('btn-call-ai').addEventListener('click', callDirectAI);
  document.getElementById('btn-switch-to-manual').addEventListener('click', () => setAIMode('manual'));

  document.getElementById('btn-export-md').addEventListener('click', exportMarkdown);
  document.getElementById('btn-export-json').addEventListener('click', exportJSON);

  // Materiality inputs: auto-save on change
  ['input-materiality', 'input-perf-materiality'].forEach(id => {
    const el = document.getElementById(id);
    if (el) el.addEventListener('change', saveMaterialityToStorage);
  });

  // Reset all review statuses
  const resetBtn = document.getElementById('btn-reset-statuses');
  if (resetBtn) resetBtn.addEventListener('click', resetAllStatuses);

  document.getElementById('filter-bar').addEventListener('click', (e) => {
    const btn = e.target.closest('[data-filter]');
    if (!btn) return;
    document.querySelectorAll('.filter-btn').forEach(b => b.classList.remove('active'));
    btn.classList.add('active');
    applyFilter(btn.dataset.filter);
  });

  // pdf.js worker
  if (typeof pdfjsLib !== 'undefined') {
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js';
  }

  initKnowledgePanel();
}

// ─── 设置 ─────────────────────────────────────────────────────────────────────

function loadSettings() {
  loadMaterialityFromStorage();
  try {
    const saved = JSON.parse(localStorage.getItem('audit_config') || '{}');
    if (saved.tolerance != null) document.getElementById('input-tolerance').value = saved.tolerance;
    if (saved.coverageThreshold != null) document.getElementById('input-coverage').value = Math.round(saved.coverageThreshold * 100);
    if (saved.aiMode) setAIMode(saved.aiMode);
    if (saved.ai) {
      if (saved.ai.baseUrl) document.getElementById('input-baseurl').value = saved.ai.baseUrl;
      if (saved.ai.model) document.getElementById('input-model').value = saved.ai.model;
      if (saved.ai.key) document.getElementById('input-apikey').value = saved.ai.key;
    }
  } catch (e) { /* ignore */ }
}

function saveSettings() {
  const cfg = {
    tolerance: parseFloat(document.getElementById('input-tolerance').value) || 0.01,
    coverageThreshold: (parseFloat(document.getElementById('input-coverage').value) || 70) / 100,
    aiMode: _aiMode,
    ai: {
      baseUrl: document.getElementById('input-baseurl').value.trim() || 'https://api.deepseek.com/v1',
      model: document.getElementById('input-model').value.trim() || 'deepseek-chat',
      key: document.getElementById('input-apikey').value.trim()
    }
  };
  try { localStorage.setItem('audit_config', JSON.stringify(cfg)); } catch (e) { /* ignore */ }
  document.getElementById('settings-panel').hidden = true;
  showStatus('设置已保存', 'ok');
}

function getCurrentConfig() {
  try {
    const saved = JSON.parse(localStorage.getItem('audit_config') || '{}');
    return Object.assign({}, DEFAULT_CONFIG, {
      tolerance: saved.tolerance || DEFAULT_CONFIG.tolerance,
      coverageThreshold: saved.coverageThreshold || DEFAULT_CONFIG.coverageThreshold,
      ai: Object.assign({}, DEFAULT_CONFIG.ai, saved.ai || {})
    });
  } catch (e) { return Object.assign({}, DEFAULT_CONFIG); }
}

function setAIMode(mode) {
  _aiMode = mode;
  document.getElementById('btn-mode-manual').classList.toggle('active', mode === 'manual');
  document.getElementById('btn-mode-direct').classList.toggle('active', mode === 'direct');
  document.getElementById('direct-settings').hidden = mode !== 'direct';
  // also update the result panel if visible
  const manualPanel = document.getElementById('manual-mode-panel');
  const directPanel = document.getElementById('direct-mode-panel');
  if (manualPanel) manualPanel.hidden = mode !== 'manual';
  if (directPanel) directPanel.hidden = mode !== 'direct';

  const info = document.getElementById('ai-mode-info');
  if (info) {
    info.textContent = mode === 'manual'
      ? '手动模式：生成提示词 → 复制到网页 AI → 把返回 JSON 贴回此处解析'
      : '直连模式：浏览器直接调用 API（需填入 API Key，可能受 CORS 限制）';
  }
}

// ─── 文件上传 ──────────────────────────────────────────────────────────────────

function initDropzone(dropId, inputId, accepts, onFile, prefix) {
  const drop = document.getElementById(dropId);
  const input = document.getElementById(inputId);

  drop.addEventListener('click', () => input.click());
  drop.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
  drop.addEventListener('dragover', (e) => { e.preventDefault(); drop.classList.add('dragover'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('dragover'));
  drop.addEventListener('drop', (e) => {
    e.preventDefault();
    drop.classList.remove('dragover');
    const file = e.dataTransfer.files[0];
    if (file) validateAndLoad(file, accepts, onFile, prefix);
  });
  input.addEventListener('change', () => {
    if (input.files[0]) validateAndLoad(input.files[0], accepts, onFile, prefix);
    input.value = '';
  });
}

function validateAndLoad(file, accepts, onFile, prefix) {
  const ext = '.' + file.name.split('.').pop().toLowerCase();
  if (!accepts.includes(ext)) {
    showFileError(prefix, `不支持的格式：${ext}，请上传 ${accepts.join(' 或 ')} 文件`);
    return;
  }
  clearFileError(prefix);
  onFile(file);
}

function handleWorkpaper(file) {
  _wpFile = file;
  _wpFileName = file.name;
  showFileInfo('wp', file.name, file.size);
  document.getElementById('btn-run').disabled = false;
}

function handleRequirements(file) {
  _reqFile = file;
  showFileInfo('req', file.name, file.size);
}

function showFileInfo(prefix, name, size) {
  const el = document.getElementById(prefix + '-file-info');
  el.hidden = false;
  el.textContent = `✓ ${name}（${(size / 1024).toFixed(0)} KB）`;
  el.className = 'dropzone-file file-ok';
}

function showFileError(prefix, msg) {
  const el = document.getElementById(prefix + '-error');
  el.hidden = false;
  el.textContent = msg;
}

function clearFileError(prefix) {
  const el = document.getElementById(prefix + '-error');
  el.hidden = true;
  el.textContent = '';
}

// ─── 解析 ──────────────────────────────────────────────────────────────────────

async function parseWorkpaper(file) {
  if (typeof XLSX === 'undefined') throw new Error('SheetJS 未加载。请确认 vendor/xlsx.full.min.js 存在并刷新页面。');
  const ab = await file.arrayBuffer();
  const wb = XLSX.read(ab, { type: 'array', cellFormula: true, cellNF: true, cellText: true });
  return extractModel(wb);
}

async function parseRequirementsFile(file) {
  const ext = file.name.split('.').pop().toLowerCase();
  if (ext === 'docx') {
    if (typeof mammoth === 'undefined') throw new Error('mammoth.js 未加载，无法解析 Word 文件。请确认 vendor/mammoth.browser.min.js 存在。');
    const ab = await file.arrayBuffer();
    const result = await mammoth.extractRawText({ arrayBuffer: ab });
    if (!result.value || result.value.trim().length < 10) {
      throw new Error('Word 文件内容为空或无法提取，请确认文件包含可复制的文字。');
    }
    return result.value;
  } else if (ext === 'pdf') {
    if (typeof pdfjsLib === 'undefined') throw new Error('pdf.js 未加载，无法解析 PDF。请确认 vendor/pdf.min.js 存在。');
    const ab = await file.arrayBuffer();
    let text = '';
    try {
      const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(ab) }).promise;
      for (let i = 1; i <= pdf.numPages; i++) {
        const page = await pdf.getPage(i);
        const content = await page.getTextContent();
        text += content.items.map(item => item.str).join(' ') + '\n';
      }
    } catch (e) {
      throw new Error('PDF 解析失败：' + e.message + '。如果是扫描件 PDF，请换成可复制文字的版本。');
    }
    if (!text.trim() || text.trim().length < 10) {
      throw new Error('PDF 未能提取到文字，可能是扫描件。请使用可复制文字的版本，或将内容复制为 .txt 文件后上传。');
    }
    return text;
  }
  throw new Error('不支持的格式：' + ext);
}

// ─── 主流程 ───────────────────────────────────────────────────────────────────

async function runAnalysis() {
  if (!_wpFile) { showStatus('请先上传审计底稿（.xlsx）', 'err'); return; }

  const btn = document.getElementById('btn-run');
  btn.disabled = true;
  showStatus('正在解析底稿…', 'loading');
  _aiResult = null;
  document.getElementById('results-section').hidden = true;

  try {
    _model = await parseWorkpaper(_wpFile);
    showStatus('规则引擎检查中…', 'loading');

    // 读取并保存重要性水平
    const mat = getMaterialityValues();
    _materialityLevel = mat.level;
    _perfMateriality = mat.perf;
    saveMaterialityToStorage();

    const cfg = getCurrentConfig();
    const engineFindings = runRules(_model, cfg);

    // 科目自动识别
    _detectedSubjects = detectSubjects(_model);
    const kFindings = runKnowledgeRules(_model, _detectedSubjects);
    _ruleFindings = [...engineFindings, ...kFindings];

    let reqText = null;
    _reqText = null;
    if (_reqFile) {
      showStatus('解析甲方要求文件…', 'loading');
      reqText = await parseRequirementsFile(_reqFile);
      _reqText = reqText;
    }

    // 准备 AI 提示词（注入科目知识库）
    const activeSubj = getActiveSubjects();
    _currentPrompt = reqText
      ? buildDualPrompt(_model, reqText, _ruleFindings, activeSubj)
      : buildSinglePrompt(_model, _ruleFindings, activeSubj);

    // 渲染结果
    renderResults(reqText);
    showStatus('规则检查完成。' + (_reqFile ? '已生成 AI 符合性提示词，请按 AI 复核区域操作。' : '可进行 AI 实质性复核。'), 'ok');
  } catch (e) {
    showStatus('出错：' + e.message, 'err');
  } finally {
    btn.disabled = false;
  }
}

function renderResults(reqText) {
  document.getElementById('results-section').hidden = false;
  renderSubjectTags(_detectedSubjects);
  renderSummary(_ruleFindings, []);

  // Conformance matrix（需要 reqText 且 AI 结果才显示）
  document.getElementById('conformance-section').hidden = true;

  // AI 区域
  const aiModeInfo = document.getElementById('ai-mode-info');
  aiModeInfo.textContent = _aiMode === 'manual'
    ? '手动模式：生成提示词 → 复制到网页 AI → 把返回 JSON 贴回此处解析'
    : '直连模式：浏览器直接调用 API（需填入 API Key，可能受 CORS 限制）';

  document.getElementById('manual-mode-panel').hidden = _aiMode !== 'manual';
  document.getElementById('direct-mode-panel').hidden = _aiMode !== 'direct';
  document.getElementById('prompt-preview').hidden = true;
  document.getElementById('btn-toggle-prompt').textContent = '查看提示词 ▼';
  document.getElementById('ai-response-input').value = '';
  document.getElementById('ai-parse-error').hidden = true;
  document.getElementById('cors-hint').hidden = true;
  document.getElementById('ai-calling-status').textContent = '';

  renderFindings(_ruleFindings, []);
  renderAssertionMatrices();
  updateStatusSummary();
  applyFilter('all');
}

function renderSummary(ruleFindings, aiFindings) {
  const all = [...ruleFindings, ...aiFindings];
  const hi = all.filter(f => f.severity === '高').length;
  const mi = all.filter(f => f.severity === '中').length;
  const lo = all.filter(f => f.severity === '低').length;
  const fromRule = all.filter(f => f.source === 'rule').length;
  const fromAI = all.filter(f => f.source === 'ai').length;

  document.getElementById('summary-stats').innerHTML = `
    <span class="stat-item stat-high"><span class="dot">●</span> 高 <strong>${hi}</strong></span>
    <span class="stat-item stat-mid"><span class="dot">●</span> 中 <strong>${mi}</strong></span>
    <span class="stat-item stat-low"><span class="dot">●</span> 低 <strong>${lo}</strong></span>
    <span class="stat-sep">|</span>
    <span class="stat-item">规则引擎 <strong>${fromRule}</strong></span>
    <span class="stat-item">AI <strong>${fromAI}</strong></span>
    <span class="stat-sep">|</span>
    <span class="stat-item">共 <strong>${all.length}</strong> 条</span>
  `;

  // 已识别错报汇总
  const errorTotalEl = document.getElementById('error-total-row');
  if (errorTotalEl) {
    const withAmount = all.filter(f => typeof f.amount === 'number');
    if (withAmount.length > 0 && _materialityLevel) {
      const totalErr = withAmount.reduce((s, f) => s + f.amount, 0);
      const exceeded = totalErr >= _materialityLevel;
      errorTotalEl.innerHTML = `<span class="err-total-label">已识别错报汇总：</span>`
        + `<strong class="${exceeded ? 'err-exceeded' : ''}">${fmtAmount(totalErr)}</strong>`
        + ` / 重要性 ${fmtAmount(_materialityLevel)}`
        + (exceeded ? `<span class="err-badge-major">累计超过重要性水平</span>` : `<span class="err-badge-ok">未超过重要性水平</span>`);
      errorTotalEl.hidden = false;
    } else {
      errorTotalEl.hidden = true;
    }
  }
  const extraEl = document.getElementById('summary-extra');
  if (extraEl) extraEl.hidden = false;
}

function renderConformanceMatrix(conformance) {
  const section = document.getElementById('conformance-section');
  const tbody = document.getElementById('conformance-tbody');
  if (!conformance || conformance.length === 0) { section.hidden = true; return; }

  tbody.innerHTML = '';
  conformance.forEach(item => {
    const statusClass = {
      '满足': 'cs-met', '部分满足': 'cs-partial', '缺失': 'cs-miss', '不符': 'cs-fail'
    }[item.status] || 'cs-miss';

    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td class="conf-req">${esc(item.requirement || '')}</td>
      <td><span class="conf-status ${statusClass}">${esc(item.status || '')}</span></td>
      <td class="conf-evidence">${esc(item.evidence || '—')}</td>
      <td class="conf-gap">${esc(item.gap || '—')}</td>
      <td class="conf-suggestion">${esc(item.suggestion || '—')}</td>
    `;
    tbody.appendChild(tr);
  });
  section.hidden = false;
}

function renderFindings(ruleFindings, aiFindings) {
  const list = document.getElementById('findings-list');
  list.innerHTML = '';
  const all = [...ruleFindings, ...(aiFindings || [])];
  all.sort((a, b) => SEV_RANK[a.severity] - SEV_RANK[b.severity]);

  if (all.length === 0) {
    document.getElementById('no-findings').hidden = false;
    return;
  }
  document.getElementById('no-findings').hidden = true;

  all.forEach(f => {
    // Feature 1: 重要性判断
    let effSev = f.severity;
    let matTag = '';
    if (typeof f.amount === 'number' && _perfMateriality != null) {
      if (f.amount >= _perfMateriality) {
        if (SEV_RANK[effSev] > SEV_RANK['高']) effSev = '高';
        matTag = `<span class="mat-label mat-major">超过可容忍错报·重大</span>`;
      } else {
        matTag = `<span class="mat-label mat-minor">未达可容忍错报·可汇总</span>`;
      }
    }

    // Feature 4: 复核状态
    const status = loadFindingStatus(f);
    const statusClass = status === 'handled' ? 'finding-handled' : status === 'na' ? 'finding-na' : '';

    // Feature 2: 底稿位置按钮
    const cellLoc = parseCellLoc(f);
    const ctxBtn = (f.source === 'rule' && cellLoc)
      ? `<button class="btn-ctx">查看底稿位置 ▾</button>`
      : (f.source === 'ai' ? '' : '');

    const card = document.createElement('div');
    card.className = `finding-card finding-${effSev} finding-src-${f.source} ${statusClass}`;
    card.dataset.severity = f.severity;
    card.dataset.effSeverity = effSev;
    card.dataset.source = f.source;
    card.dataset.status = status;

    card.innerHTML = `
      <div class="card-header">
        <span class="sev-badge sev-badge-${effSev}">${effSev}</span>
        <span class="card-category">${esc(f.category)}</span>
        <span class="card-source">${f.source === 'rule' ? '规则引擎' : 'AI'}</span>
        <code class="card-loc">${esc(f.loc || f.sheet || '')}</code>
        ${matTag}
        <div class="status-selector">
          <button class="status-btn${status === 'pending' ? ' active' : ''}" data-status="pending">待处理</button><button class="status-btn${status === 'handled' ? ' active' : ''}" data-status="handled">已处理</button><button class="status-btn${status === 'na' ? ' active' : ''}" data-status="na">不适用</button>
        </div>
      </div>
      <div class="card-title">${esc(f.title)}</div>
      ${f.detail && f.detail !== f.title ? `<div class="card-detail">${esc(f.detail)}</div>` : ''}
      ${f.suggestion ? `<div class="card-suggestion"><span class="label-suggestion">建议：</span>${esc(f.suggestion)}</div>` : ''}
      ${ctxBtn ? `<div class="card-actions">${ctxBtn}</div><div class="cell-context-panel" hidden></div>` : ''}
    `;

    // Feature 4 status selector events
    card.querySelectorAll('.status-btn').forEach(btn => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const newStatus = btn.dataset.status;
        saveFindingStatus(f, newStatus);
        card.dataset.status = newStatus;
        card.querySelectorAll('.status-btn').forEach(b => b.classList.toggle('active', b.dataset.status === newStatus));
        card.classList.remove('finding-handled', 'finding-na');
        if (newStatus === 'handled') card.classList.add('finding-handled');
        if (newStatus === 'na') card.classList.add('finding-na');
        updateStatusSummary();
      });
    });

    // Feature 2 context expand
    if (cellLoc) {
      const ctxBtnEl = card.querySelector('.btn-ctx');
      const ctxPanel = card.querySelector('.cell-context-panel');
      if (ctxBtnEl && ctxPanel) {
        ctxBtnEl.addEventListener('click', (e) => {
          e.stopPropagation();
          if (!ctxPanel.hidden) {
            ctxPanel.hidden = true;
            ctxBtnEl.textContent = '查看底稿位置 ▾';
            return;
          }
          const ctx = extractCellContext(_model, cellLoc.sheetName, cellLoc.cellAddr);
          ctxPanel.innerHTML = ctx
            ? renderCellContextHTML(ctx, cellLoc.cellAddr)
            : '<div class="ctx-err">无法定位单元格上下文（可能超出范围）</div>';
          ctxPanel.hidden = false;
          ctxBtnEl.textContent = '收起底稿位置 ▲';
        });
      }
    }

    list.appendChild(card);
  });
}

function applyFilter(filter) {
  const cards = document.querySelectorAll('.finding-card');
  cards.forEach(card => {
    let show = true;
    const sev = card.dataset.effSeverity || card.dataset.severity;
    if (filter === 'sev-高') show = sev === '高';
    else if (filter === 'sev-中') show = sev === '中';
    else if (filter === 'sev-低') show = sev === '低';
    else if (filter === 'src-rule') show = card.dataset.source === 'rule';
    else if (filter === 'src-ai') show = card.dataset.source === 'ai';
    else if (filter === 'status-pending') show = card.dataset.status === 'pending';
    else if (filter === 'status-handled') show = card.dataset.status === 'handled' || card.dataset.status === 'na';
    card.hidden = !show;
  });

  const visibleCount = [...cards].filter(c => !c.hidden).length;
  document.getElementById('no-findings').hidden = visibleCount > 0 || cards.length === 0;
}

// ─── AI 操作 ──────────────────────────────────────────────────────────────────

function formatManualPrompt(prompt) {
  return `[系统角色设定]\n${prompt.system}\n\n${'─'.repeat(60)}\n\n[分析请求]\n${prompt.user}`;
}

function copyPrompt() {
  if (!_currentPrompt) { alert('请先点击"开始自查"生成提示词'); return; }
  const text = formatManualPrompt(_currentPrompt);
  navigator.clipboard.writeText(text).then(() => {
    const btn = document.getElementById('btn-copy-prompt');
    const orig = btn.textContent;
    btn.textContent = '✓ 已复制';
    setTimeout(() => { btn.textContent = orig; }, 2000);
  }).catch(() => {
    document.getElementById('prompt-content').textContent = formatManualPrompt(_currentPrompt);
    document.getElementById('prompt-preview').hidden = false;
    alert('自动复制失败，请手动选择下方文本框内容复制。');
  });
}

function togglePromptPreview() {
  if (!_currentPrompt) { alert('请先点击"开始自查"生成提示词'); return; }
  const preview = document.getElementById('prompt-preview');
  const btn = document.getElementById('btn-toggle-prompt');
  if (preview.hidden) {
    document.getElementById('prompt-content').textContent = formatManualPrompt(_currentPrompt);
    preview.hidden = false;
    btn.textContent = '收起提示词 ▲';
  } else {
    preview.hidden = true;
    btn.textContent = '查看提示词 ▼';
  }
}

function parseAIResponse() {
  const raw = document.getElementById('ai-response-input').value.trim();
  const errEl = document.getElementById('ai-parse-error');
  if (!raw) { errEl.textContent = '请先将 AI 返回的内容粘贴到输入框。'; errEl.hidden = false; return; }
  try {
    const result = parseConformanceResponse(raw);
    mergeAIResult(result);
    errEl.hidden = true;
    document.getElementById('ai-response-input').value = '';
  } catch (e) {
    errEl.textContent = e.message;
    errEl.hidden = false;
  }
}

async function callDirectAI() {
  const cfg = getCurrentConfig();
  if (!cfg.ai.key) {
    document.getElementById('ai-calling-status').textContent = '请先在设置中填入 API Key。';
    document.getElementById('settings-panel').hidden = false;
    return;
  }
  const btn = document.getElementById('btn-call-ai');
  const statusEl = document.getElementById('ai-calling-status');
  btn.disabled = true;
  statusEl.textContent = '正在调用 AI，请稍候…';

  try {
    const reqText = _reqText || (_reqFile ? await parseRequirementsFile(_reqFile).catch(() => null) : null);
    const result = await callAIDual(_model, reqText, _ruleFindings, cfg, getActiveSubjects());
    mergeAIResult(result);
    statusEl.textContent = 'AI 复核完成。';
    document.getElementById('cors-hint').hidden = true;
  } catch (e) {
    statusEl.textContent = '调用失败：' + e.message;
    if (e.isCors) {
      document.getElementById('cors-hint').hidden = false;
    }
  } finally {
    btn.disabled = false;
  }
}

function mergeAIResult(result) {
  _aiResult = result;
  renderSummary(_ruleFindings, result.findings);
  renderConformanceMatrix(result.conformance);
  renderFindings(_ruleFindings, result.findings);
  renderAssertionMatrices();
  updateStatusSummary();
  applyFilter('all');
  showStatus(`AI 复核完成：${result.conformance.length} 条要求对照，${result.findings.length} 条问题发现`, 'ok');
}

// ─── 导出 ─────────────────────────────────────────────────────────────────────

function exportMarkdown() {
  const allFindings = [..._ruleFindings, ...(_aiResult ? _aiResult.findings : [])];
  const conformance = _aiResult ? _aiResult.conformance : [];
  const now = new Date().toLocaleString('zh-CN');
  let md = `# 审计底稿自查报告\n\n生成时间：${now}\n\n`;
  md += `## 汇总\n\n`;
  md += `| 严重度 | 数量 |\n|--------|------|\n`;
  ['高', '中', '低'].forEach(s => {
    md += `| ${s} | ${allFindings.filter(f => f.severity === s).length} |\n`;
  });
  md += `\n总计：${allFindings.length} 条问题\n\n`;

  if (conformance.length > 0) {
    md += `## 要求符合性矩阵\n\n`;
    md += `| 要求摘要 | 状态 | 底稿证据 | 差距 | 建议 |\n|----------|------|----------|------|------|\n`;
    conformance.forEach(c => {
      md += `| ${c.requirement || ''} | ${c.status || ''} | ${c.evidence || '—'} | ${c.gap || '—'} | ${c.suggestion || '—'} |\n`;
    });
    md += '\n';
  }

  md += `## 问题清单\n\n`;
  allFindings.sort((a, b) => SEV_RANK[a.severity] - SEV_RANK[b.severity]).forEach((f, i) => {
    const status = loadFindingStatus(f);
    const statusLabel = { pending: '待处理', handled: '已处理', na: '不适用' }[status] || '待处理';
    md += `### ${i + 1}. [${f.severity}] ${f.title}\n\n`;
    md += `- **来源**：${f.source === 'rule' ? '规则引擎' : 'AI 复核'}\n`;
    md += `- **类别**：${f.category}\n`;
    md += `- **处理状态**：${statusLabel}\n`;
    if (f.loc || f.sheet) md += `- **位置**：\`${f.loc || f.sheet}\`\n`;
    if (typeof f.amount === 'number') md += `- **差异金额**：${fmtAmount(f.amount)}\n`;
    if (f.detail && f.detail !== f.title) md += `- **详情**：${f.detail}\n`;
    if (f.suggestion) md += `- **建议**：${f.suggestion}\n`;
    md += '\n';
  });

  downloadFile(md, `审计自查报告_${datestamp()}.md`, 'text/markdown');
}

function exportJSON() {
  const data = {
    generated: new Date().toISOString(),
    workpaper: _wpFile ? _wpFile.name : null,
    requirements: _reqFile ? _reqFile.name : null,
    summary: {
      high: [..._ruleFindings, ...(_aiResult ? _aiResult.findings : [])].filter(f => f.severity === '高').length,
      mid: [..._ruleFindings, ...(_aiResult ? _aiResult.findings : [])].filter(f => f.severity === '中').length,
      low: [..._ruleFindings, ...(_aiResult ? _aiResult.findings : [])].filter(f => f.severity === '低').length
    },
    conformance: _aiResult ? _aiResult.conformance : [],
    ruleFindings: _ruleFindings.map(f => Object.assign({}, f, { reviewStatus: loadFindingStatus(f) })),
    aiFindings: (_aiResult ? _aiResult.findings : []).map(f => Object.assign({}, f, { reviewStatus: loadFindingStatus(f) }))
  };
  downloadFile(JSON.stringify(data, null, 2), `审计自查报告_${datestamp()}.json`, 'application/json');
}

function downloadFile(content, filename, type) {
  const blob = new Blob([content], { type: type + ';charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

// ─── 工具 ──────────────────────────────────────────────────────────────────────

function showStatus(msg, type) {
  const el = document.getElementById('run-status');
  el.textContent = msg;
  el.className = 'run-status status-' + type;
}

function esc(s) {
  return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function datestamp() {
  const d = new Date();
  return `${d.getFullYear()}${String(d.getMonth()+1).padStart(2,'0')}${String(d.getDate()).padStart(2,'0')}`;
}

// ─── 知识库 UI ─────────────────────────────────────────────────────────────────

function renderSubjectTags(subjects) {
  const el = document.getElementById('subject-detection');
  if (!el) return;
  if (!subjects || subjects.length === 0) {
    el.innerHTML = '<span class="subject-none">未识别到已知科目（知识库增强功能不激活）</span>';
    return;
  }
  const label = document.createElement('span');
  label.className = 'subject-detection-label';
  label.textContent = '识别到科目：';
  el.innerHTML = '';
  el.appendChild(label);
  subjects.forEach(s => {
    const tag = document.createElement('label');
    tag.className = 'subject-tag';
    const cb = document.createElement('input');
    cb.type = 'checkbox';
    cb.checked = true;
    cb.dataset.subject = s;
    cb.addEventListener('change', rebuildPrompt);
    tag.appendChild(cb);
    tag.appendChild(document.createTextNode(' ' + s));
    el.appendChild(tag);
  });
}

function getActiveSubjects() {
  const el = document.getElementById('subject-detection');
  if (!el) return _detectedSubjects.slice();
  const checked = [...el.querySelectorAll('input[type=checkbox]:checked')];
  return checked.map(cb => cb.dataset.subject);
}

function rebuildPrompt() {
  if (!_model) return;
  const activeSubj = getActiveSubjects();
  _currentPrompt = _reqText
    ? buildDualPrompt(_model, _reqText, _ruleFindings, activeSubj)
    : buildSinglePrompt(_model, _ruleFindings, activeSubj);
  const preview = document.getElementById('prompt-preview');
  if (preview && !preview.hidden) {
    document.getElementById('prompt-content').textContent = formatManualPrompt(_currentPrompt);
  }
}

function initKnowledgePanel() {
  const KB = (typeof AUDIT_KNOWLEDGE !== 'undefined') ? AUDIT_KNOWLEDGE : null;
  const panel = document.getElementById('knowledge-panel');
  if (!panel) return;

  if (!KB) { panel.hidden = true; return; }
  panel.hidden = false;

  const toggle = document.getElementById('knowledge-toggle');
  const content = document.getElementById('knowledge-content');
  if (toggle) {
    toggle.addEventListener('click', () => {
      const open = content.hidden;
      content.hidden = !open;
      toggle.textContent = open ? '科目审计要点速查 ▲' : '科目审计要点速查 ▼';
    });
  }

  const select = document.getElementById('knowledge-select');
  if (!select) return;
  Object.keys(KB).forEach(subj => {
    const opt = document.createElement('option');
    opt.value = subj;
    opt.textContent = subj;
    select.appendChild(opt);
  });
  select.addEventListener('change', () => renderKnowledgeDetail(select.value));
  if (Object.keys(KB).length > 0) renderKnowledgeDetail(Object.keys(KB)[0]);
}

function renderKnowledgeDetail(subj) {
  const KB = (typeof AUDIT_KNOWLEDGE !== 'undefined') ? AUDIT_KNOWLEDGE : null;
  const el = document.getElementById('knowledge-detail');
  if (!el || !KB || !KB[subj]) return;

  const e = KB[subj];
  const row = (label, content) => content && content.length
    ? `<div class="kd-section"><span class="kd-label">${label}</span><span class="kd-value">${content}</span></div>`
    : '';
  const tags = arr => arr && arr.length ? arr.map(s => `<span class="kd-tag">${esc(s)}</span>`).join(' ') : '—';
  const list = arr => arr && arr.length ? '<ul class="kd-list">' + arr.map(s => `<li>${esc(s)}</li>`).join('') + '</ul>' : '—';
  const progList = arr => arr && arr.length
    ? '<ul class="kd-list">' + arr.map(p => `<li>${esc(p.p)} <span class="kd-assertion">（${esc(p.a)}）</span></li>`).join('') + '</ul>'
    : '—';
  const defects = arr => arr && arr.length
    ? '<ul class="kd-defect-list">' + arr.map(s => `<li>⚠ ${esc(s)}</li>`).join('') + '</ul>'
    : '—';

  el.innerHTML = `
    ${row('重点认定', tags(e.focusAssertions))}
    <div class="kd-section"><span class="kd-label">关键程序</span><span class="kd-value">${progList(e.keyPrograms)}</span></div>
    ${row('必备底稿', tags(e.requiredPapers))}
    ${e.estimates && e.estimates.length ? row('会计估计', tags(e.estimates)) : ''}
    <div class="kd-section"><span class="kd-label">常见缺陷</span><span class="kd-value">${defects(e.commonDefects)}</span></div>
    <div class="kd-disclaimer">准则编号以现行有效版本为准</div>
  `;
}
