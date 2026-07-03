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
// 规则引擎专用：严格数值判定，仅认已是数值类型的单元格（原参考实现行为不变）。
// 文本型单元格（含"1年以内""序号=1"等看似数字实为标签/叙述的内容）一律视为非数值，
// 避免"勾稽/校验"类规则误把叙述文字中的字样命中、或"合计校验"累加到表头标签。
const numOf = (cell) => (cell && typeof cell.v === 'number') ? cell.v : null;
// AP / JET 等录入模块专用：宽松数值解析，兼容部分系统导出的"文本型金额"单元格
// （如科目余额以字符串形式存储的 "1,234,567.89"）。要求去除千分位/空白后整串必须是
// 合法数字（用 Number() 而非 parseFloat()），避免把 "1年以内""3年以上" 这类文本
// 从字符串前缀误解析出一个数字。
const numOfLoose = (cell) => {
  if (!cell) return null;
  if (typeof cell.v === 'number') return cell.v;
  const s = String(cell.w || cell.v || '').replace(/[,，\s]/g, '');
  if (s === '') return null;
  const n = Number(s);
  return isNaN(n) ? null : n;
};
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
  const overallEl  = document.getElementById('input-materiality');
  const perfEl     = document.getElementById('input-perf-materiality');
  const trivialEl  = document.getElementById('input-trivial-materiality');
  let overall  = parseMaterialityInput(overallEl  ? overallEl.value  : '');
  let perf     = parseMaterialityInput(perfEl     ? perfEl.value     : '');
  let trivial  = parseMaterialityInput(trivialEl  ? trivialEl.value  : '');
  if (overall && !perf)    perf    = Math.round(overall * 0.75 * 100) / 100;
  if (perf && !overall)    overall = Math.round(perf / 0.75 * 100) / 100;
  if (perf && !trivial)    trivial = Math.round(perf * 0.05 * 100) / 100;
  return { overall, performance: perf, trivial };
}

function saveMaterialityToStorage() {
  try {
    const overallEl = document.getElementById('input-materiality');
    const perfEl    = document.getElementById('input-perf-materiality');
    const trivialEl = document.getElementById('input-trivial-materiality');
    localStorage.setItem('audit_materiality', JSON.stringify({
      overall:     overallEl  ? overallEl.value  : '',
      performance: perfEl     ? perfEl.value     : '',
      trivial:     trivialEl  ? trivialEl.value  : ''
    }));
  } catch(e) {}
}

function loadMaterialityFromStorage() {
  try {
    const obj = JSON.parse(localStorage.getItem('audit_materiality') || '{}');
    const overallEl = document.getElementById('input-materiality');
    const perfEl    = document.getElementById('input-perf-materiality');
    const trivialEl = document.getElementById('input-trivial-materiality');
    // backward compat: old format had {level, perf}
    if (overallEl && (obj.overall || obj.level)) overallEl.value = obj.overall || obj.level || '';
    if (perfEl    && (obj.performance || obj.perf)) perfEl.value = obj.performance || obj.perf || '';
    if (trivialEl && obj.trivial)    trivialEl.value  = obj.trivial;
  } catch(e) {}
  updateMatCascadeDisplay();
}

function updateMatCascadeDisplay() {
  const el = document.getElementById('mat-cascade-display');
  if (!el) return;
  const mat = getMaterialityValues();
  if (!mat.overall && !mat.performance && !mat.trivial) { el.hidden = true; return; }
  const parts = [];
  if (mat.overall)      parts.push(`整体 ${fmtAmount(mat.overall)}`);
  if (mat.performance)  parts.push(`执行 ${fmtAmount(mat.performance)}`);
  if (mat.trivial)      parts.push(`微小临界 ${fmtAmount(mat.trivial)}`);
  el.textContent = parts.join(' → ');
  el.hidden = false;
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

  const apSection = buildAPContextSection();
  const user = `【甲方/委托方要求原文】
${reqText}
${knowledgeSection ? '\n' + knowledgeSection + '\n' : ''}${apSection ? '\n' + apSection + '\n' : ''}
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

  const apSection = buildAPContextSection();
  const user = `${knowledgeSection ? knowledgeSection + '\n\n' : ''}${apSection ? apSection + '\n\n' : ''}【规则引擎已发现的机械性问题（请勿重复）】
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

// ─── 错报汇总表（Summary of Misstatements）──────────────────────────────────

function msStorageKey() {
  return 'audit_ms_' + hashStr(_wpFileName || '__nofile__');
}

function saveMisstatementsToStorage() {
  if (!_wpFileName) return;
  try { localStorage.setItem(msStorageKey(), JSON.stringify(_misstatements)); } catch(e) {}
}

function loadMisstatementsFromStorage() {
  try { return JSON.parse(localStorage.getItem(msStorageKey()) || '[]'); } catch(e) { return []; }
}

function msClassify(amount) {
  if (_trivialMateriality != null && amount < _trivialMateriality) return 'trivial';
  if (_perfMateriality != null && amount >= _perfMateriality)       return 'major';
  if (_perfMateriality != null || _overallMateriality != null)      return 'aggregate';
  return 'unknown';
}

function buildAutoMisstatements(findingsList) {
  return findingsList
    .filter(f => typeof f.amount === 'number' && f.amount > 0)
    .map(f => ({
      id: 'auto_' + f.id,
      source: f.source,
      description: (f.category ? `[${f.category}] ` : '') + f.title,
      subject: f.sheet || f.loc || '',
      amount: f.amount,
      direction: '高估利润',
      type: '事实错报',
      status: '未更正'
    }));
}

function initMisstatements() {
  const allFindings = [..._ruleFindings, ...(_aiResult ? _aiResult.findings : [])];
  const autoRows  = buildAutoMisstatements(allFindings);
  const saved     = loadMisstatementsFromStorage();
  const savedMap  = {};
  saved.forEach(s => { savedMap[s.id] = s; });

  // 对已有 auto 行合并用户修改过的 direction/type/status
  const mergedAuto = autoRows.map(row => {
    const s = savedMap[row.id];
    return s ? Object.assign({}, row, { direction: s.direction, type: s.type, status: s.status }) : row;
  });

  const manualRows = saved.filter(s => s.source === 'manual');
  _misstatements = [...mergedAuto, ...manualRows];
  saveMisstatementsToStorage();
  renderMisstatementsTable();
}

function addManualMisstatement() {
  _misstatements.push({
    id: 'manual_' + (_msNextId++),
    source: 'manual',
    description: '手动添加项目',
    subject: '',
    amount: 0,
    direction: '高估利润',
    type: '事实错报',
    status: '未更正'
  });
  saveMisstatementsToStorage();
  renderMisstatementsTable();
}

function deleteMisstatement(id) {
  _misstatements = _misstatements.filter(m => m.id !== id);
  saveMisstatementsToStorage();
  renderMisstatementsTable();
}

function computeMisstatementsData() {
  const trivialItems    = _misstatements.filter(m => msClassify(m.amount) === 'trivial');
  const nonTrivial      = _misstatements.filter(m => msClassify(m.amount) !== 'trivial');
  const corrected       = nonTrivial.filter(m => m.status === '已更正');
  const uncorrected     = nonTrivial.filter(m => m.status === '未更正');
  const correctedTotal  = corrected.reduce((s, m) => s + m.amount, 0);
  const highEstimate    = uncorrected.filter(m => m.direction === '高估利润').reduce((s, m) => s + m.amount, 0);
  const lowEstimate     = uncorrected.filter(m => m.direction === '低估利润').reduce((s, m) => s + m.amount, 0);
  const reclassify      = uncorrected.filter(m => m.direction === '仅重分类').reduce((s, m) => s + m.amount, 0);
  const netProfit       = highEstimate - lowEstimate;
  const grossProfit     = highEstimate + lowEstimate;
  const uncorrectedTotal= grossProfit + reclassify;
  return { trivialCount: trivialItems.length, correctedTotal, highEstimate, lowEstimate, netProfit, grossProfit, reclassify, uncorrectedTotal };
}

function renderMisstatementsTable() {
  const section = document.getElementById('misstatements-section');
  const tbody   = document.getElementById('ms-tbody');
  if (!section || !tbody) return;
  section.hidden = false;
  tbody.innerHTML = '';

  const CLS_LABELS  = { trivial: '明显微小·不累计', major: '重大·必调', aggregate: '需汇总', unknown: '—' };
  const CLS_STYLES  = { trivial: 'ms-cls-trivial', major: 'ms-cls-major', aggregate: 'ms-cls-aggregate', unknown: 'ms-cls-unknown' };
  const DIR_OPTS    = ['高估利润', '低估利润', '仅重分类'];
  const TYPE_OPTS   = ['事实错报', '判断错报', '推断错报'];
  const STATUS_OPTS = ['未更正', '已更正'];

  function sel(opts, val, id, field) {
    return `<select class="ms-select" data-id="${esc(id)}" data-field="${field}">`
      + opts.map(o => `<option${o === val ? ' selected' : ''}>${esc(o)}</option>`).join('')
      + '</select>';
  }

  _misstatements.forEach(m => {
    const cls = msClassify(m.amount);
    const tr  = document.createElement('tr');
    tr.dataset.msRow = m.id;
    if (cls === 'trivial')       tr.classList.add('ms-row-trivial');
    if (m.status === '已更正')   tr.classList.add('ms-row-corrected');
    const isManual = m.source === 'manual';

    const descCell = isManual
      ? `<input class="ms-input ms-input-desc" value="${esc(m.description)}" data-id="${esc(m.id)}" data-field="description" placeholder="事项描述">`
      : `<span class="ms-text-auto" title="${esc(m.description)}">${esc(m.description.length > 42 ? m.description.slice(0, 42) + '…' : m.description)}</span>`;
    const subjCell = isManual
      ? `<input class="ms-input ms-input-subj" value="${esc(m.subject)}" data-id="${esc(m.id)}" data-field="subject" placeholder="科目">`
      : `<span>${esc(m.subject)}</span>`;
    const amtCell = isManual
      ? `<input class="ms-input ms-input-num" type="number" value="${m.amount}" data-id="${esc(m.id)}" data-field="amount" min="0" step="1">`
      : `<span>${fmtAmount(m.amount)}</span>`;

    tr.innerHTML = `
      <td class="ms-desc-td">${descCell}</td>
      <td>${subjCell}</td>
      <td class="ms-num-td">${amtCell}</td>
      <td>${sel(DIR_OPTS, m.direction, m.id, 'direction')}</td>
      <td>${sel(TYPE_OPTS, m.type, m.id, 'type')}</td>
      <td>${sel(STATUS_OPTS, m.status, m.id, 'status')}</td>
      <td><span class="ms-cls-badge ${CLS_STYLES[cls]}">${esc(CLS_LABELS[cls])}</span></td>
      <td class="ms-act-td"><button class="btn-ghost btn-sm ms-btn-del" data-id="${esc(m.id)}">删除</button></td>
    `;
    tbody.appendChild(tr);
  });

  if (_misstatements.length === 0) {
    const tr = document.createElement('tr');
    tr.innerHTML = '<td colspan="8" style="text-align:center;color:var(--text-3);padding:16px;">暂无错报记录，点击"手动添加错报"新增</td>';
    tbody.appendChild(tr);
  }

  // Select 变更：不重渲染，仅更新模型和 footer
  tbody.querySelectorAll('.ms-select').forEach(sel => {
    sel.addEventListener('change', () => {
      const id = sel.dataset.id, field = sel.dataset.field;
      const m = _misstatements.find(x => x.id === id);
      if (!m) return;
      m[field] = sel.value;
      saveMisstatementsToStorage();
      if (field === 'status') {
        const tr = tbody.querySelector(`[data-ms-row="${id}"]`);
        if (tr) {
          tr.classList.toggle('ms-row-corrected', sel.value === '已更正');
          tr.classList.toggle('ms-row-trivial', msClassify(m.amount) === 'trivial');
        }
      }
      updateMisstatementsFooter();
    });
  });

  // Input 变更（仅手动行）
  tbody.querySelectorAll('.ms-input').forEach(inp => {
    inp.addEventListener('change', () => {
      const id = inp.dataset.id, field = inp.dataset.field;
      const m = _misstatements.find(x => x.id === id);
      if (!m) return;
      if (field === 'amount') {
        const v = parseFloat(inp.value);
        m.amount = (isNaN(v) || v < 0) ? 0 : v;
        inp.value = m.amount;
        saveMisstatementsToStorage();
        renderMisstatementsTable(); // 金额变化需重渲染分类标签
      } else {
        m[field] = inp.value;
        saveMisstatementsToStorage();
      }
    });
  });

  // 删除按钮
  tbody.querySelectorAll('.ms-btn-del').forEach(btn => {
    btn.addEventListener('click', () => deleteMisstatement(btn.dataset.id));
  });

  updateMisstatementsFooter();
}

function updateMisstatementsFooter() {
  const data = computeMisstatementsData();
  renderMistatementsTotals(data);
  renderMisstatementsConclusion(data);
}

function renderMistatementsTotals(data) {
  const el = document.getElementById('ms-totals');
  if (!el) return;
  const rows = [];
  if (data.trivialCount > 0) rows.push(`<div class="ms-total-row">明显微小（不计入累计）：<strong>${data.trivialCount} 笔</strong></div>`);
  rows.push(`<div class="ms-total-row">已更正错报合计：<strong>${esc(fmtAmount(data.correctedTotal))}</strong></div>`);
  rows.push(`<div class="ms-total-row">未更正错报合计（绝对值合计）：<strong>${esc(fmtAmount(data.uncorrectedTotal))}</strong></div>`);
  if (data.grossProfit > 0 || data.highEstimate > 0 || data.lowEstimate > 0) {
    rows.push(`<div class="ms-total-sub">高估利润 ${esc(fmtAmount(data.highEstimate))}，低估利润 ${esc(fmtAmount(data.lowEstimate))}，轧差净影响 ${esc(fmtAmount(data.netProfit))}</div>`);
  }
  if (data.reclassify > 0) rows.push(`<div class="ms-total-sub">仅重分类：${esc(fmtAmount(data.reclassify))}</div>`);
  el.innerHTML = rows.join('');
}

function renderMisstatementsConclusion(data) {
  const el = document.getElementById('ms-conclusion');
  if (!el) return;
  const uncTotal = data.uncorrectedTotal;
  let cls, msg;
  if (!_overallMateriality && !_perfMateriality) {
    cls = 'ms-conclusion-none';
    msg = `未设置重要性水平，无法比较。未更正错报绝对合计：${fmtAmount(uncTotal)}`;
  } else if (_overallMateriality && uncTotal >= _overallMateriality) {
    cls = 'ms-conclusion-major';
    msg = `未更正错报合计 ${fmtAmount(uncTotal)} ≥ 整体重要性 ${fmtAmount(_overallMateriality)}，财报可能存在重大错报，需提请被审计单位调整，或考虑非无保留意见。`;
  } else if (_perfMateriality && uncTotal >= _perfMateriality) {
    cls = 'ms-conclusion-warn';
    msg = `未更正错报合计 ${fmtAmount(uncTotal)} 达到实际执行的重要性（${fmtAmount(_perfMateriality)}）但未超过整体重要性（${_overallMateriality ? fmtAmount(_overallMateriality) : '未设置'}），需评估是否提请调整并复核未更正错报理由。`;
  } else {
    cls = 'ms-conclusion-ok';
    const perf = _perfMateriality ? fmtAmount(_perfMateriality) : '未设置';
    msg = `未更正错报合计 ${fmtAmount(uncTotal)} 低于实际执行的重要性（${perf}），未更正错报不重大。`;
  }
  el.innerHTML = `<div class="ms-conclusion-item ${cls}">${esc(msg)}</div>`;
}

function getMisstatementsMarkdown() {
  const mat = { overall: _overallMateriality, performance: _perfMateriality, trivial: _trivialMateriality };
  let md = `## 错报汇总表（Summary of Misstatements）\n\n`;
  md += `### 三级重要性\n\n`;
  md += `| 层级 | 金额 |\n|------|------|\n`;
  md += `| 财务报表整体重要性 | ${mat.overall ? fmtAmount(mat.overall) : '未设置'} |\n`;
  md += `| 实际执行的重要性 | ${mat.performance ? fmtAmount(mat.performance) : '未设置'} |\n`;
  md += `| 明显微小临界值 | ${mat.trivial ? fmtAmount(mat.trivial) : '未设置'} |\n\n`;

  if (_misstatements.length > 0) {
    md += `### 错报明细\n\n`;
    md += `| 事项/来源 | 涉及科目 | 金额 | 方向 | 错报类型 | 状态 | 重要性分类 |\n`;
    md += `|----------|----------|------|------|----------|------|------------|\n`;
    const CLS = { trivial: '明显微小·不累计', major: '重大·必调', aggregate: '需汇总', unknown: '—' };
    _misstatements.forEach(m => {
      const cls = CLS[msClassify(m.amount)] || '—';
      md += `| ${m.description} | ${m.subject} | ${fmtAmount(m.amount)} | ${m.direction} | ${m.type} | ${m.status} | ${cls} |\n`;
    });
    md += '\n';
  }

  const data = computeMisstatementsData();
  md += `### 汇总\n\n`;
  if (data.trivialCount > 0) md += `- 明显微小（不累计）：${data.trivialCount} 笔\n`;
  md += `- 已更正错报合计：${fmtAmount(data.correctedTotal)}\n`;
  md += `- 未更正错报合计（绝对合计）：${fmtAmount(data.uncorrectedTotal)}\n`;
  if (data.grossProfit > 0) md += `  - 高估利润 ${fmtAmount(data.highEstimate)}，低估利润 ${fmtAmount(data.lowEstimate)}，轧差净影响 ${fmtAmount(data.netProfit)}\n`;
  if (data.reclassify > 0) md += `  - 仅重分类：${fmtAmount(data.reclassify)}\n`;

  // 结论
  const uncTotal = data.uncorrectedTotal;
  md += `\n### 结论\n\n`;
  if (!_overallMateriality && !_perfMateriality) {
    md += `未设置重要性水平。未更正错报合计：${fmtAmount(uncTotal)}\n`;
  } else if (_overallMateriality && uncTotal >= _overallMateriality) {
    md += `**未更正错报合计（${fmtAmount(uncTotal)}）超过整体重要性（${fmtAmount(_overallMateriality)}），需提请调整或考虑非无保留意见。**\n`;
  } else if (_perfMateriality && uncTotal >= _perfMateriality) {
    md += `未更正错报合计（${fmtAmount(uncTotal)}）达到执行重要性（${fmtAmount(_perfMateriality)}），需评估是否提请调整。\n`;
  } else {
    md += `未更正错报合计（${fmtAmount(uncTotal)}）低于执行重要性，不重大。\n`;
  }
  return md;
}

// ─── 分析性程序 — 常量与纯计算 ─────────────────────────────────────────────────

const AP_THRESHOLDS = {
  changeAlert:   0.30,  // ±30% 变动高亮
  arVsRevGap:    0.05,  // 应收增速超收入增速5%报警
  grossDropPct:  2,     // 毛利率下降2个百分点报警
  invVsRevGap:   0.05,  // 存货增速超收入增速5%报警
  turnoverDays:  15,    // 周转天数延长15天报警
  expRateGap:    0.03   // 费用率变动3%报警
};

const TB_KW = {
  name:    [/科目名称/, /科目/, /项目名称/, /项目/, /账户/, /名称/],
  current: [/本期期末/, /本期余额/, /期末余额/, /本期发生/, /本期/, /期末/, /本年/, /当期/],
  prior:   [/上期期末/, /上年期末/, /上期余额/, /年初余额/, /年初/, /上期/, /上年/, /前期/, /去年/]
};

const AP_ACC = {
  revenue:     /营业收入|主营业务收入/,
  cogs:        /营业成本|主营业务成本/,
  netProfit:   /净利润/,
  ar:          /应收账款/,
  inventory:   /存货/,
  curAssets:   /流动资产/,
  curLiab:     /流动负债/,
  totalAssets: /总资产|资产合计|资产总计/,
  totalLiab:   /总负债|负债合计|负债总计/,
  ocf:         /经营活动产生的现金流量净额|经营活动现金流量净额/,
  salesExp:    /销售费用/,
  adminExp:    /管理费用/,
  finExp:      /财务费用/
};

function parsePctInput(val) {
  const s = String(val || '').replace(/[,%\s]/g, '').trim();
  const n = parseFloat(s);
  return isNaN(n) ? null : n > 1 ? n / 100 : n;
}

function fmt2(n) {
  if (n == null || typeof n !== 'number') return '—';
  return n.toFixed(2);
}

function fmtPct(n) {
  if (n == null || typeof n !== 'number') return '—';
  return (n * 100).toFixed(1) + '%';
}

function autoDetectTBColumns(model) {
  const firstSheet = model[0];
  if (!firstSheet || !firstSheet.rows.length) return null;
  // 扫描前8行寻找表头行
  for (let ri = 0; ri < Math.min(8, firstSheet.rows.length); ri++) {
    const row = firstSheet.rows[ri];
    const texts = row.map(c => txt(c));
    const nameCol    = texts.findIndex(t => TB_KW.name.some(k => k.test(t)));
    const currentCol = texts.findIndex(t => TB_KW.current.some(k => k.test(t)));
    const priorCol   = texts.findIndex(t => TB_KW.prior.some(k => k.test(t)));
    if (nameCol >= 0 && (currentCol >= 0 || priorCol >= 0)) {
      return { headerRow: ri, nameCol, currentCol, priorCol, headers: texts };
    }
  }
  // 降级：假设第一行是表头，取前三列
  const headers = (firstSheet.rows[0] || []).map(c => txt(c));
  return { headerRow: 0, nameCol: 0, currentCol: 1, priorCol: 2, headers, uncertain: true };
}

function extractTBAccounts(model, colMap) {
  const firstSheet = model[0];
  if (!firstSheet) return [];
  const accounts = [];
  for (let ri = colMap.headerRow + 1; ri < firstSheet.rows.length; ri++) {
    const row = firstSheet.rows[ri];
    if (!row) continue;
    const name = txt(row[colMap.nameCol]);
    if (!name || /合计|小计|总计|汇总/.test(name)) continue;
    const cur = colMap.currentCol >= 0 ? numOfLoose(row[colMap.currentCol]) : null;
    const pri = colMap.priorCol   >= 0 ? numOfLoose(row[colMap.priorCol])   : null;
    if (cur == null && pri == null) continue;
    accounts.push({ name, current: cur || 0, prior: pri || 0 });
  }
  return accounts;
}

function calcVariances(accounts) {
  return accounts.map(a => {
    const change     = a.current - a.prior;
    const changeRate = a.prior !== 0 ? change / Math.abs(a.prior) : null;
    return { name: a.name, current: a.current, prior: a.prior, change, changeRate };
  }).sort((a, b) => {
    const ra = a.changeRate != null ? Math.abs(a.changeRate) : -1;
    const rb = b.changeRate != null ? Math.abs(b.changeRate) : -1;
    return rb - ra;
  });
}

function calcFinancialRatios(accounts) {
  const get = (key) => accounts.find(a => AP_ACC[key] && AP_ACC[key].test(a.name)) || null;
  const div = (n, d) => (d && d !== 0 && n != null) ? n / d : null;
  const pct = (v) => v != null ? v * 100 : null;

  const rev = get('revenue'), cogs = get('cogs'), np = get('netProfit');
  const ar  = get('ar'),      inv  = get('inventory');
  const ca  = get('curAssets'), cl = get('curLiab');
  const ta  = get('totalAssets'), tl = get('totalLiab');
  const sexp = get('salesExp'), aexp = get('adminExp'), fexp = get('finExp');

  const ratios = [];

  if (rev && cogs) {
    ratios.push({ key: 'grossMargin', name: '毛利率', formula: '(营业收入−营业成本)/营业收入',
      cur: pct(div(rev.current - cogs.current, rev.current)),
      pri: pct(div(rev.prior   - cogs.prior,   rev.prior)),   unit: '%' });
  }
  if (rev && np) {
    ratios.push({ key: 'netMargin', name: '净利率', formula: '净利润/营业收入',
      cur: pct(div(np.current, rev.current)), pri: pct(div(np.prior, rev.prior)), unit: '%' });
  }
  if (rev && ar) {
    const avgAR  = (ar.current + ar.prior) / 2;
    const tCur   = div(rev.current, avgAR);
    const tPri   = div(rev.prior,   ar.prior);
    ratios.push({ key: 'arTurnover', name: '应收账款周转率', formula: '营业收入/平均应收账款',
      cur: tCur, pri: tPri, unit: '次' });
    ratios.push({ key: 'arDays', name: '应收账款周转天数', formula: '365/周转率',
      cur: tCur ? 365/tCur : null, pri: tPri ? 365/tPri : null, unit: '天' });
  }
  if (cogs && inv) {
    const avgInv = (inv.current + inv.prior) / 2;
    const tCur   = div(cogs.current, avgInv);
    const tPri   = div(cogs.prior,   inv.prior);
    ratios.push({ key: 'invTurnover', name: '存货周转率', formula: '营业成本/平均存货',
      cur: tCur, pri: tPri, unit: '次' });
    ratios.push({ key: 'invDays', name: '存货周转天数', formula: '365/周转率',
      cur: tCur ? 365/tCur : null, pri: tPri ? 365/tPri : null, unit: '天' });
  }
  if (rev && ta) {
    const avgTA = (ta.current + ta.prior) / 2;
    ratios.push({ key: 'assetTurnover', name: '总资产周转率', formula: '营业收入/平均总资产',
      cur: div(rev.current, avgTA), pri: null, unit: '次' });
  }
  if (ca && cl) {
    ratios.push({ key: 'currentRatio', name: '流动比率', formula: '流动资产/流动负债',
      cur: div(ca.current, cl.current), pri: div(ca.prior, cl.prior), unit: '倍' });
  }
  if (ca && cl && inv) {
    ratios.push({ key: 'quickRatio', name: '速动比率', formula: '(流动资产−存货)/流动负债',
      cur: div(ca.current - inv.current, cl.current),
      pri: div(ca.prior   - inv.prior,   cl.prior),   unit: '倍' });
  }
  if (ta && tl) {
    ratios.push({ key: 'debtRatio', name: '资产负债率', formula: '总负债/总资产',
      cur: pct(div(tl.current, ta.current)), pri: pct(div(tl.prior, ta.prior)), unit: '%' });
  }
  if (rev && sexp && aexp) {
    const eTotalCur = (sexp.current||0) + (aexp.current||0) + (fexp ? (fexp.current||0) : 0);
    const eTotalPri = (sexp.prior||0)   + (aexp.prior||0)   + (fexp ? (fexp.prior||0)   : 0);
    ratios.push({ key: 'expenseRate', name: '期间费用率', formula: '期间费用/营业收入',
      cur: pct(div(eTotalCur, rev.current)), pri: pct(div(eTotalPri, rev.prior)), unit: '%' });
  }
  return ratios;
}

function detectAPAnomalies(accounts, ratios, industryGM) {
  const alerts = [];
  let seq = 0;
  const push = (rule, detail, meaning, sev) =>
    alerts.push({ id: 'AP' + (++seq), rule, detail, meaning, severity: sev || '中', pushed: false });

  const get  = (key) => accounts.find(a => AP_ACC[key] && AP_ACC[key].test(a.name)) || null;
  const gr   = (a)   => (!a || a.prior === 0) ? null : (a.current - a.prior) / Math.abs(a.prior);
  const rat  = (key) => ratios.find(r => r.key === key) || null;

  const rev = get('revenue'), ar = get('ar'), inv = get('inventory'), ocf = get('ocf');
  const revG = gr(rev), arG = gr(ar), invG = gr(inv);
  const gm = rat('grossMargin'), arD = rat('arDays'), invD = rat('invDays'), expR = rat('expenseRate');

  // 1. 应收增速 > 收入增速
  if (revG != null && arG != null && arG > revG + AP_THRESHOLDS.arVsRevGap) {
    push('应收增速 > 收入增速',
      `应收增速 ${fmtPct(arG)}，收入增速 ${fmtPct(revG)}，差距 ${fmtPct(arG - revG)}`,
      '收入真实性存疑，或回款放缓、信用政策放松、坏账风险上升。建议复核截止日后回款及信用政策。', '高');
  }

  // 2. 收入增长但毛利率下降
  if (gm && revG != null && revG > 0 && gm.cur != null && gm.pri != null) {
    const drop = gm.pri - gm.cur;
    if (drop > AP_THRESHOLDS.grossDropPct) {
      push('收入增长但毛利率下降',
        `收入增速 ${fmtPct(revG)}，毛利率 ${fmt2(gm.pri)}% → ${fmt2(gm.cur)}%，下降 ${fmt2(drop)} pp`,
        '成本结构异常，或收入虚增（收入入账但无对应成本/毛利被稀释）。建议审查成本分摊与收入确认时点。', '高');
    }
  }

  // 3. 收入增长但经营现金流下降/为负
  if (ocf && revG != null && revG > 0) {
    const ocfG = gr(ocf);
    if (ocfG != null && ocfG < 0) {
      push('收入增长但经营现金流为负/下降',
        `收入增速 ${fmtPct(revG)}，经营现金流净额 ${fmtAmount(ocf.prior)} → ${fmtAmount(ocf.current)}`,
        '收入质量差，存在"纸面利润"风险。建议关注收入确认政策、应收账款质量及现金回收情况。', '高');
    } else if (ocfG != null && ocfG < revG - 0.20) {
      push('经营现金流增速显著低于收入增速',
        `收入增速 ${fmtPct(revG)}，经营现金流增速 ${fmtPct(ocfG)}`,
        '收入与现金流背离，关注收入质量与应收账款回收能力。', '中');
    }
  }

  // 4. 存货增速 > 收入增速
  if (revG != null && invG != null && invG > revG + AP_THRESHOLDS.invVsRevGap) {
    push('存货增速 > 收入增速',
      `存货增速 ${fmtPct(invG)}，收入增速 ${fmtPct(revG)}，差距 ${fmtPct(invG - revG)}`,
      '存货积压、呆滞，跌价准备可能计提不足。建议关注存货周转情况及减值测试。', '中');
  }

  // 5. 应收周转天数延长
  if (arD && arD.cur != null && arD.pri != null && arD.cur - arD.pri > AP_THRESHOLDS.turnoverDays) {
    push('应收账款周转天数显著延长',
      `周转天数 ${fmt2(arD.pri)} 天 → ${fmt2(arD.cur)} 天，增加 ${fmt2(arD.cur - arD.pri)} 天`,
      '应收变现能力下降，可能存在坏账风险。建议关注账龄分析及坏账准备充足性。', '中');
  }

  // 6. 存货周转天数延长
  if (invD && invD.cur != null && invD.pri != null && invD.cur - invD.pri > AP_THRESHOLDS.turnoverDays) {
    push('存货周转天数显著延长',
      `周转天数 ${fmt2(invD.pri)} 天 → ${fmt2(invD.cur)} 天，增加 ${fmt2(invD.cur - invD.pri)} 天`,
      '存货变现能力下降，可能有滞销或积压问题，关注跌价准备计提。', '中');
  }

  // 7. 毛利率与行业均值偏差
  if (industryGM != null && gm && gm.cur != null) {
    const diff = Math.abs(gm.cur - industryGM * 100);
    if (diff > 10) {
      push('毛利率显著偏离行业均值',
        `本期毛利率 ${fmt2(gm.cur)}%，行业参考 ${fmt2(industryGM * 100)}%，偏差 ${fmt2(diff)} pp`,
        '需管理层解释毛利率差异，关注定价政策、成本核算及产品结构。', '中');
    }
  }

  // 8. 费用率异常波动
  if (expR && expR.cur != null && expR.pri != null) {
    const change = Math.abs(expR.cur - expR.pri) / 100;
    if (change > AP_THRESHOLDS.expRateGap) {
      push('期间费用率异常波动',
        `费用率 ${fmt2(expR.pri)}% → ${fmt2(expR.cur)}%，变动 ${fmtPct(change)}`,
        '费用跨期或分类问题，或费用管控能力显著变化。建议关注费用真实性及期间归属。', '低');
    }
  }

  return alerts;
}

function buildAPContextSection() {
  if (!_apAnomalies || _apAnomalies.length === 0) return '';
  const lines = ['【分析性程序异常预警（供 AI 复核时聚焦高风险区域）】'];
  _apAnomalies.forEach(a => {
    lines.push(`- [${a.severity}] ${a.rule}：${a.detail}`);
    lines.push(`  审计关注：${a.meaning}`);
  });
  return lines.join('\n');
}

// ─── 会计分录测试（JET）— 常量与纯计算 ─────────────────────────────────────────

const JET_THRESHOLDS = {
  roundAmountMin:    100000,  // 整数大额：金额下限
  roundAmountUnit:   10000,   // 整数大额：凑整单位
  riskSummaryAmount: 100000,  // 摘要为空/模糊 + 大额：金额下限
  rarePairMaxFreq:   1,       // 罕见科目组合：全量频次 <= 此值判定为罕见
  nonBusinessStart:  20,      // 非工作时间：起点（含）
  nonBusinessEnd:    8,       // 非工作时间：终点（不含）
  periodEndDays:     5,       // 资产负债表日前后 N 天
  outlierPercentile: 0.95,    // 异常大额：同科目分位数
  outlierMultiplier: 3,       // 异常大额：超过分位数的倍数
  outlierMinSamples: 5,       // 异常大额：启用分位数判断所需最少样本
  materialityGapPct: 0.05,    // 临近执行重要性："卡线"区间（重要性的 95%~100%）
  manualAdjMinCount: 5,       // 单一用户手工调整凭证数量阈值
  dayConcentrationMultiplier: 3, // 单日凭证集中度：超过日均张数的倍数
  dayConcentrationMinCount: 3     // 单日凭证集中度：触发所需最少张数
};

const JET_RISK_SUMMARY_WORDS = /调整|更正|重分类|平账|其他/;
const JET_REVENUE_RE = /营业收入|主营业务收入|其他业务收入/;
const JET_EXPENSE_RE = /费用|营业成本|主营业务成本/;

// 列关键词：按"最具体优先"的顺序逐个尝试，命中即占用该列，避免"科目"泛匹配抢占"科目编码"等专用列
const JET_KW = {
  voucherNo:   [/凭证字号/, /凭证编号/, /凭证号/],
  date:        [/记账日期/, /过账日期/, /制单日期/, /业务日期/, /日期/],
  summary:     [/摘要说明/, /摘要/, /备注/],
  subjectCode: [/科目编码/, /科目代码/, /会计科目编码/],
  debit:       [/借方金额/, /借方发生额/, /借方/],
  credit:      [/贷方金额/, /贷方发生额/, /贷方/],
  subjectName: [/科目名称/, /会计科目/, /科目/],
  preparer:    [/制单人/, /录入人/, /经办人/],
  reviewer:    [/审核人/, /复核人/],
  voucherType: [/凭证类型/, /单据类型/],
  timestamp:   [/录入时间/, /时间戳/, /制单时间/]
};

function autoDetectJETColumns(model) {
  const firstSheet = model[0];
  if (!firstSheet || !firstSheet.rows.length) return null;
  for (let ri = 0; ri < Math.min(8, firstSheet.rows.length); ri++) {
    const row = firstSheet.rows[ri];
    const texts = row.map(c => txt(c));
    const used = new Set();
    const find = (patterns) => {
      for (const re of patterns) {
        const idx = texts.findIndex((t, i) => !used.has(i) && t && re.test(t));
        if (idx >= 0) { used.add(idx); return idx; }
      }
      return -1;
    };
    const map = {
      voucherNo:   find(JET_KW.voucherNo),
      date:        find(JET_KW.date),
      summary:     find(JET_KW.summary),
      subjectCode: find(JET_KW.subjectCode),
      debit:       find(JET_KW.debit),
      credit:      find(JET_KW.credit),
      subjectName: find(JET_KW.subjectName),
      preparer:    find(JET_KW.preparer),
      reviewer:    find(JET_KW.reviewer),
      voucherType: find(JET_KW.voucherType),
      timestamp:   find(JET_KW.timestamp)
    };
    const hasCore = map.date >= 0 && map.voucherNo >= 0 && map.debit >= 0 && map.credit >= 0 &&
                    (map.subjectName >= 0 || map.subjectCode >= 0);
    if (hasCore) return Object.assign({ headerRow: ri, headers: texts }, map);
  }
  const headers = (firstSheet.rows[0] || []).map(c => txt(c));
  return Object.assign({ headerRow: 0, headers, uncertain: true }, {
    date: 0, voucherNo: 1, summary: 2, subjectCode: -1, subjectName: 3, debit: 4, credit: 5,
    preparer: -1, reviewer: -1, voucherType: -1, timestamp: -1
  });
}

function parseJETDate(cell) {
  if (!cell) return null;
  const s = txt(cell);
  if (s) {
    let m = s.match(/(\d{4})[-\/.年](\d{1,2})[-\/.月](\d{1,2})/);
    if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    m = s.match(/^(\d{4})(\d{2})(\d{2})$/);
    if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  }
  if (typeof cell.v === 'number' && cell.v > 20000 && cell.v < 80000) {
    const ms = Math.round((cell.v - 25569) * 86400 * 1000);
    const d = new Date(ms);
    if (!isNaN(d.getTime())) return d;
  }
  if (s) {
    const d2 = new Date(s);
    if (!isNaN(d2.getTime())) return d2;
  }
  return null;
}

function jetIsoDate(d) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function extractJETEntries(model, colMap) {
  const firstSheet = model[0];
  if (!firstSheet) return [];
  const entries = [];
  let seq = 0;
  for (let ri = colMap.headerRow + 1; ri < firstSheet.rows.length; ri++) {
    const row = firstSheet.rows[ri];
    if (!row) continue;
    const nameCell = colMap.subjectName >= 0 ? row[colMap.subjectName] : null;
    const codeCell = colMap.subjectCode >= 0 ? row[colMap.subjectCode] : null;
    const name = txt(nameCell) || txt(codeCell);
    const voucherNo = colMap.voucherNo >= 0 ? txt(row[colMap.voucherNo]) : '';
    const dateVal = colMap.date >= 0 ? parseJETDate(row[colMap.date]) : null;
    const debit  = colMap.debit  >= 0 ? (numOfLoose(row[colMap.debit])  || 0) : 0;
    const credit = colMap.credit >= 0 ? (numOfLoose(row[colMap.credit]) || 0) : 0;
    if (!name && !voucherNo && !dateVal && debit === 0 && credit === 0) continue;
    if (/^(合计|小计|总计|汇总)/.test(name || '')) continue;
    entries.push({
      rowIndex: ri,
      seq: seq++,
      date: dateVal,
      dateText: dateVal ? jetIsoDate(dateVal) : (colMap.date >= 0 ? txt(row[colMap.date]) : ''),
      voucherNo,
      summary:     colMap.summary     >= 0 ? txt(row[colMap.summary])     : '',
      subjectCode: codeCell ? txt(codeCell) : '',
      subjectName: name,
      debit, credit,
      preparer:    colMap.preparer    >= 0 ? txt(row[colMap.preparer])    : '',
      reviewer:    colMap.reviewer    >= 0 ? txt(row[colMap.reviewer])    : '',
      voucherType: colMap.voucherType >= 0 ? txt(row[colMap.voucherType]) : '',
      timestamp:   colMap.timestamp   >= 0 ? txt(row[colMap.timestamp])   : ''
    });
  }
  return entries;
}

function groupJETByVoucher(entries) {
  const map = new Map();
  entries.forEach(e => {
    const key = e.voucherNo || ('__no_no_' + e.rowIndex);
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(e);
  });
  return map;
}

function jetIsWeekend(d) {
  const day = d.getDay();
  return day === 0 || day === 6;
}

// 规则引擎：对全量分录跑一遍确定性异常筛查规则（每条命中生成一个 ruleHit，
// ruleHit.entries 记录其涉及的具体分录行；无具体行的聚合类发现 entries 为 []）。
// 性能：科目对频次、同科目金额分布均用一次遍历 + Map/分组统计，不做 O(n²) 全量比对。
function detectJETAnomalies(entries, opts = {}) {
  const th = Object.assign({}, JET_THRESHOLDS, opts.thresholds || {});
  const periodEndDate   = opts.periodEndDate || null;
  const perfMateriality = opts.perfMateriality || null;
  const sensitiveNames  = opts.sensitiveNames || [];
  const alerts = [];
  let seq = 0;
  const push = (rule, dimension, severity, detail, meaning, loc, refEntries) =>
    alerts.push({
      id: 'JET' + (++seq), rule, dimension, severity, detail, meaning, loc,
      entries: refEntries || []
    });

  const vouchers = groupJETByVoucher(entries);

  // ── 金额维度：整数大额 ──────────────────────────────────────────────────────
  entries.forEach(e => {
    const amt = Math.max(e.debit, e.credit);
    if (amt >= th.roundAmountMin && amt % th.roundAmountUnit === 0) {
      push('整数大额', '金额', '中',
        `凭证 ${e.voucherNo}｜${e.subjectName}｜金额 ${fmtAmount(amt)}（${th.roundAmountUnit}整数倍）`,
        '整数凑整金额常为估计或人为操纵迹象，建议核实业务实质及原始单据。',
        `第${e.rowIndex + 1}行`, [e]);
    }
  });

  // ── 金额维度：临近执行重要性水平（"卡线"）──────────────────────────────────
  if (perfMateriality) {
    entries.forEach(e => {
      const amt = Math.max(e.debit, e.credit);
      if (amt >= perfMateriality * (1 - th.materialityGapPct) && amt < perfMateriality) {
        push('金额临近执行重要性水平', '金额', '中',
          `凭证 ${e.voucherNo}｜${e.subjectName}｜金额 ${fmtAmount(amt)}，执行重要性 ${fmtAmount(perfMateriality)}`,
          '金额刚好低于执行重要性水平，疑似"卡线"分拆，可能有意规避审计程序关注。',
          `第${e.rowIndex + 1}行`, [e]);
      }
    });
  }

  // ── 金额维度：异常大额（远超同科目分布）────────────────────────────────────
  const bySubject = new Map();
  entries.forEach(e => {
    const amt = Math.max(e.debit, e.credit);
    if (amt <= 0) return;
    if (!bySubject.has(e.subjectName)) bySubject.set(e.subjectName, []);
    bySubject.get(e.subjectName).push({ e, amt });
  });
  bySubject.forEach((list) => {
    if (list.length < th.outlierMinSamples) return;
    const sorted = [...list].sort((a, b) => a.amt - b.amt);
    const idx = Math.min(sorted.length - 1, Math.ceil(th.outlierPercentile * sorted.length) - 1);
    const p95 = sorted[idx].amt;
    const cutoff = p95 * th.outlierMultiplier;
    list.forEach(({ e, amt }) => {
      if (amt > cutoff && amt > p95) {
        push('异常大额（远超同科目分布）', '金额', '高',
          `凭证 ${e.voucherNo}｜${e.subjectName}｜金额 ${fmtAmount(amt)}，该科目 ${(th.outlierPercentile * 100).toFixed(0)}分位数 ${fmtAmount(p95)}，超过 ${th.outlierMultiplier} 倍`,
          '金额远超该科目正常分布区间，建议核实业务背景及支持性文件。',
          `第${e.rowIndex + 1}行`, [e]);
      }
    });
  });

  // ── 时间维度：周末 / 节假日入账 ─────────────────────────────────────────────
  entries.forEach(e => {
    if (e.date && jetIsWeekend(e.date)) {
      push('周末/节假日入账', '时间', '中',
        `凭证 ${e.voucherNo}｜日期 ${e.dateText}（${'日一二三四五六'[e.date.getDay()]}）｜${e.subjectName} ${fmtAmount(Math.max(e.debit, e.credit))}`,
        '非正常工作日入账，可能存在管理层凌驾于控制之上或异常操作，建议核实经办人及业务背景。',
        `第${e.rowIndex + 1}行`, [e]);
    }
  });

  // ── 时间维度：非工作时间入账 ────────────────────────────────────────────────
  entries.forEach(e => {
    if (!e.timestamp) return;
    const m = e.timestamp.match(/(\d{1,2}):(\d{2})/);
    if (!m) return;
    const hour = Number(m[1]);
    if (hour >= th.nonBusinessStart || hour < th.nonBusinessEnd) {
      push('非工作时间入账', '时间', '中',
        `凭证 ${e.voucherNo}｜录入时间 ${e.timestamp}｜${e.subjectName} ${fmtAmount(Math.max(e.debit, e.credit))}`,
        '非工作时间录入分录，偏离正常业务节奏，建议关注是否存在规避复核的意图。',
        `第${e.rowIndex + 1}行`, [e]);
    }
  });

  // ── 时间维度：临近资产负债表日的大额调整分录（需用户填写报表日，可选）──────
  if (periodEndDate) {
    const oneDay = 86400000;
    entries.forEach(e => {
      if (!e.date) return;
      const diffDays = Math.round((periodEndDate - e.date) / oneDay);
      const amt = Math.max(e.debit, e.credit);
      const isLarge = amt >= th.roundAmountMin || (perfMateriality && amt >= perfMateriality);
      if (!isLarge) return;
      if (diffDays >= 0 && diffDays <= th.periodEndDays) {
        push('资产负债表日前大额调整分录', '时间', '高',
          `凭证 ${e.voucherNo}｜日期 ${e.dateText}（距报表日 ${diffDays} 天）｜${e.subjectName} ${fmtAmount(amt)}`,
          '临近资产负债表日的大额调整分录，需关注是否用于操纵当期损益或资产负债状况。',
          `第${e.rowIndex + 1}行`, [e]);
      } else if (diffDays < 0 && diffDays >= -th.periodEndDays) {
        push('次年期初大额调整分录', '时间', '高',
          `凭证 ${e.voucherNo}｜日期 ${e.dateText}（报表日后 ${-diffDays} 天）｜${e.subjectName} ${fmtAmount(amt)}`,
          '次年期初前大额调整分录，需关注是否为跨期调节或截止问题。',
          `第${e.rowIndex + 1}行`, [e]);
      }
    });
  }

  // ── 凭证特征维度：摘要为空 / 模糊摘要 + 大额 ────────────────────────────────
  entries.forEach(e => {
    const amt = Math.max(e.debit, e.credit);
    const summaryEmpty = !e.summary;
    const summaryRisky = JET_RISK_SUMMARY_WORDS.test(e.summary || '');
    if (amt >= th.riskSummaryAmount && (summaryEmpty || summaryRisky)) {
      push(summaryEmpty ? '摘要为空的大额分录' : '模糊摘要的大额分录', '凭证特征', '高',
        `凭证 ${e.voucherNo}｜摘要「${e.summary || '（空）'}」｜${e.subjectName} ${fmtAmount(amt)}`,
        '摘要缺失或模糊配合大额金额，无法判断业务实质，建议追查原始凭证及审批记录。',
        `第${e.rowIndex + 1}行`, [e]);
    }
  });

  // ── 凭证特征维度：单边凭证 / 借贷不平 ───────────────────────────────────────
  vouchers.forEach((list, vNo) => {
    const sumD = list.reduce((s, e) => s + e.debit, 0);
    const sumC = list.reduce((s, e) => s + e.credit, 0);
    const onlyDebit  = sumD > 0 && sumC === 0;
    const onlyCredit = sumC > 0 && sumD === 0;
    if (onlyDebit || onlyCredit) {
      push('单边凭证', '凭证特征', '高',
        `凭证 ${vNo}｜仅有${onlyDebit ? '借方' : '贷方'}分录，缺少对方科目｜合计 ${fmtAmount(Math.max(sumD, sumC))}`,
        '单边凭证缺乏配比的对方科目，属于数据质量或舞弊风险信号，建议核查是否漏记或人为拆分。',
        `第${list[0].rowIndex + 1}行起`, list);
    } else if (Math.abs(sumD - sumC) > 0.01) {
      push('借贷不平', '凭证特征', '高',
        `凭证 ${vNo}｜借方合计 ${fmtAmount(sumD)}，贷方合计 ${fmtAmount(sumC)}，差额 ${fmtAmount(sumD - sumC)}`,
        '凭证借贷不平，可能存在录入错误或人为舞弊，建议立即核查原始凭证。',
        `第${list[0].rowIndex + 1}行起`, list);
    }
  });

  // ── 科目组合维度：罕见科目组合（一次遍历 + Map 统计频次，非 O(n²)）─────────
  const pairFreq = new Map();
  const pairVouchers = new Map();
  vouchers.forEach((list, vNo) => {
    const debits  = list.filter(e => e.debit  > 0);
    const credits = list.filter(e => e.credit > 0);
    debits.forEach(d => credits.forEach(c => {
      const key = d.subjectName + ' ↔ ' + c.subjectName;
      pairFreq.set(key, (pairFreq.get(key) || 0) + 1);
      if (!pairVouchers.has(key)) pairVouchers.set(key, []);
      pairVouchers.get(key).push({ vNo, d, c });
    }));
  });
  pairFreq.forEach((freq, key) => {
    if (freq > th.rarePairMaxFreq) return;
    const [dName, cName] = key.split(' ↔ ');
    const involveRevExp = JET_REVENUE_RE.test(dName) || JET_REVENUE_RE.test(cName) ||
                          JET_EXPENSE_RE.test(dName) || JET_EXPENSE_RE.test(cName);
    pairVouchers.get(key).forEach(({ vNo, d, c }) => {
      push('罕见科目组合', '科目组合', involveRevExp ? '高' : '中',
        `凭证 ${vNo}｜借「${d.subjectName}」贷「${c.subjectName}」，该科目对全量仅出现 ${freq} 次`,
        involveRevExp
          ? '收入/费用类科目与非常规科目直接对冲，需关注是否存在虚假冲减收入或费用的操纵行为。'
          : '该借贷科目组合在全量数据中极为罕见，建议核实业务背景及授权审批。',
        `第${d.rowIndex + 1}行 / 第${c.rowIndex + 1}行`, [d, c]);
    });
  });

  // ── 科目组合维度：直接冲减收入或费用的手工分录 ─────────────────────────────
  entries.forEach(e => {
    if (e.debit > 0 && JET_REVENUE_RE.test(e.subjectName)) {
      push('手工分录直接冲减收入', '科目组合', '高',
        `凭证 ${e.voucherNo}｜借方「${e.subjectName}」${fmtAmount(e.debit)}`,
        '借方直接冲减收入类科目，可能虚减收入或调节业绩，建议核实原始业务单据及审批。',
        `第${e.rowIndex + 1}行`, [e]);
    }
    if (e.credit > 0 && JET_EXPENSE_RE.test(e.subjectName) && !JET_REVENUE_RE.test(e.subjectName)) {
      push('手工分录直接冲减费用', '科目组合', '高',
        `凭证 ${e.voucherNo}｜贷方「${e.subjectName}」${fmtAmount(e.credit)}`,
        '贷方直接冲减费用类科目，可能虚减费用或调节利润，建议核实原始业务单据及审批。',
        `第${e.rowIndex + 1}行`, [e]);
    }
  });

  // ── 人员维度：制单人与审核人为同一人 ────────────────────────────────────────
  vouchers.forEach((list, vNo) => {
    const e0 = list[0];
    if (e0.preparer && e0.reviewer && e0.preparer === e0.reviewer) {
      push('制单人与审核人为同一人', '人员', '中',
        `凭证 ${vNo}｜制单人=审核人=「${e0.preparer}」`,
        '不相容职责未有效分离，存在管理层凌驾控制风险，建议加强职责分离及复核机制。',
        `第${e0.rowIndex + 1}行起`, list);
    }
  });

  // ── 人员维度：单一用户产生大量手工调整分录 ──────────────────────────────────
  const adjByPreparer = new Map();
  vouchers.forEach((list, vNo) => {
    const e0 = list[0];
    if (!e0.preparer) return;
    const isAdj = JET_RISK_SUMMARY_WORDS.test(e0.summary || '') || /手工|手动/.test(e0.voucherType || '');
    if (!isAdj) return;
    if (!adjByPreparer.has(e0.preparer)) adjByPreparer.set(e0.preparer, []);
    adjByPreparer.get(e0.preparer).push({ vNo, list });
  });
  adjByPreparer.forEach((vList, preparer) => {
    if (vList.length >= th.manualAdjMinCount) {
      const allEntries = vList.flatMap(v => v.list);
      push('单一用户产生大量手工调整分录', '人员', '中',
        `制单人「${preparer}」共产生 ${vList.length} 张手工/调整类凭证（阈值 ${th.manualAdjMinCount}）`,
        '手工调整分录集中于单一人员，建议关注该人员职责范围及授权是否恰当。',
        vList.map(v => '凭证' + v.vNo).join('、'), allEntries);
    }
  });

  // ── 人员维度：高管 / 非财务人员制单（需用户提供敏感人员名单，选填）─────────
  if (sensitiveNames.length > 0) {
    vouchers.forEach((list, vNo) => {
      const e0 = list[0];
      if (e0.preparer && sensitiveNames.includes(e0.preparer)) {
        push('高管/非财务人员制单', '人员', '高',
          `凭证 ${vNo}｜制单人「${e0.preparer}」（敏感人员名单）`,
          '高管或非财务人员直接制单，超出常规职责范围，需重点关注该分录的授权与业务实质。',
          `第${e0.rowIndex + 1}行起`, list);
      }
    });
  }

  // ── 频次维度：期末集中出现的调整分录（单日凭证张数显著放大）─────────────────
  const byDay = new Map();
  vouchers.forEach((list, vNo) => {
    const e0 = list[0];
    if (!e0.date) return;
    const key = e0.dateText;
    if (!byDay.has(key)) byDay.set(key, []);
    byDay.get(key).push({ vNo, list });
  });
  if (byDay.size > 0) {
    const counts = [...byDay.values()].map(v => v.length);
    const avg = counts.reduce((s, c) => s + c, 0) / counts.length;
    byDay.forEach((vList, day) => {
      if (avg > 0 && vList.length >= th.dayConcentrationMinCount && vList.length > avg * th.dayConcentrationMultiplier) {
        const allEntries = vList.flatMap(v => v.list);
        push('单日凭证集中放量', '频次', '中',
          `日期 ${day}｜当日凭证 ${vList.length} 张，日均 ${avg.toFixed(1)} 张`,
          '某日凭证数量异常放大，可能存在期末集中调整或批量补录，建议核实原因。',
          `凭证：${vList.map(v => v.vNo).join('、')}`, allEntries);
      }
    });
  }

  // ── 凭证特征维度：凭证号断号 / 重复号 ───────────────────────────────────────
  const voucherNos = [...vouchers.keys()].filter(k => !k.startsWith('__no_no_'));
  const numMatches = voucherNos.map(v => ({ v, m: v.match(/^(\D*)(\d+)(\D*)$/) })).filter(x => x.m);
  if (numMatches.length > 1 && numMatches.length >= voucherNos.length * 0.8) {
    const prefix = numMatches[0].m[1];
    const consistent = numMatches.filter(x => x.m[1] === prefix);
    if (consistent.length >= numMatches.length * 0.8) {
      const nums = consistent.map(x => parseInt(x.m[2], 10)).sort((a, b) => a - b);
      const numSet = new Set(nums);
      const missing = [];
      for (let i = nums[0]; i < nums[nums.length - 1] && missing.length <= 50; i++) {
        if (!numSet.has(i)) missing.push(i);
      }
      if (missing.length > 0 && missing.length <= 50) {
        push('凭证号断号', '凭证特征', '低',
          `凭证号序列 ${prefix}${nums[0]}~${prefix}${nums[nums.length - 1]} 缺失 ${missing.length} 个号码：${missing.slice(0, 10).map(n => prefix + n).join('、')}${missing.length > 10 ? '…' : ''}`,
          '凭证号不连续，可能存在作废未留痕或漏记，建议核实缺失号码对应凭证的处理情况。',
          '凭证号序列', []);
      }
    }
  }
  voucherNos.forEach(vNo => {
    const list = vouchers.get(vNo);
    const dates = new Set(list.map(e => e.dateText).filter(Boolean));
    if (dates.size > 1) {
      push('凭证号重复使用', '凭证特征', '中',
        `凭证号「${vNo}」对应 ${dates.size} 个不同日期：${[...dates].join('、')}`,
        '同一凭证号在不同日期重复出现，可能存在编号管理混乱或人为重复利用凭证号，建议核实。',
        `第${list[0].rowIndex + 1}行起`, list);
    }
  });

  return alerts;
}

// 将 ruleHit 列表按分录行聚合：同一行命中多条规则时合并展示（"命中的规则可多条"）。
// 无具体行的聚合级发现（如凭证号断号）单列在 aggregateOnly 中。
function buildJETFlaggedEntries(ruleHits) {
  const map = new Map();
  const aggregateOnly = [];
  ruleHits.forEach(hit => {
    if (!hit.entries || hit.entries.length === 0) { aggregateOnly.push(hit); return; }
    hit.entries.forEach(e => {
      let rec = map.get(e.rowIndex);
      if (!rec) { rec = { entry: e, rules: [], maxSeverity: '低' }; map.set(e.rowIndex, rec); }
      if (!rec.rules.some(r => r.hitId === hit.id)) {
        rec.rules.push({ hitId: hit.id, rule: hit.rule, dimension: hit.dimension, severity: hit.severity, detail: hit.detail, meaning: hit.meaning });
        if (SEV_RANK[hit.severity] < SEV_RANK[rec.maxSeverity]) rec.maxSeverity = hit.severity;
      }
    });
  });
  const flagged = [...map.values()].map(rec => Object.assign({}, rec, {
    ruleCount: rec.rules.length,
    amount: Math.max(rec.entry.debit, rec.entry.credit)
  }));
  flagged.sort((a, b) => b.ruleCount - a.ruleCount || b.amount - a.amount);
  return { flagged, aggregateOnly };
}

// 汇总统计：总分录数、命中异常数、按规则维度分类计数
function getJETSummaryStats(ruleHits, totalEntries) {
  const dims = ['时间', '金额', '科目组合', '凭证特征', '人员', '频次'];
  const dimCounts = {};
  dims.forEach(d => dimCounts[d] = 0);
  ruleHits.forEach(h => { dimCounts[h.dimension] = (dimCounts[h.dimension] || 0) + 1; });
  const flaggedRowSet = new Set();
  ruleHits.forEach(h => (h.entries || []).forEach(e => flaggedRowSet.add(e.rowIndex)));
  return { totalEntries, flaggedCount: flaggedRowSet.size, dimCounts, totalHits: ruleHits.length };
}

// Node.js 导出（供 test.js 使用）
if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    extractModel, runRules, serializeForAI, buildDualPrompt, buildSinglePrompt, parseConformanceResponse,
    detectSubjects, runKnowledgeRules, buildKnowledgeSection, DEFAULT_CONFIG, fmt,
    autoDetectJETColumns, extractJETEntries, detectJETAnomalies, buildJETFlaggedEntries, getJETSummaryStats,
    parseJETDate, groupJETByVoucher, JET_THRESHOLDS
  };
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
let _wpFileName = null;          // 底稿文件名（用于复核状态 localStorage key）
let _materialityLevel = null;    // 整体重要性（兼容旧引用）
let _overallMateriality = null;  // 整体重要性
let _perfMateriality = null;     // 实际执行的重要性
let _trivialMateriality = null;  // 明显微小临界值
let _misstatements = [];         // 错报汇总表行
let _msNextId = 1;

// AP 模块全局变量
let _tbFile       = null;
let _tbAccounts   = [];
let _tbColMap     = null;
let _apVariances  = [];
let _apRatios     = [];
let _apAnomalies  = [];
let _apPushedIds  = new Set();
let _apFindingSeq = 0;

// JET 模块全局变量
let _jetFile         = null;
let _jetColMap       = null;
let _jetEntries       = [];
let _jetRuleHits      = [];
let _jetFlagged       = [];
let _jetAggregateOnly = [];
let _jetSummaryStats  = null;
let _jetPushedIds     = new Set();
let _jetFindingSeq    = 0;

// ─── 分析性程序 — UI / 事件 ──────────────────────────────────────────────────────

function renderColMapPanel(colMap) {
  const section = document.getElementById('ap-col-map-section');
  if (!section) return;
  const headers = (colMap.headers || []).map(esc);
  const mkOpts = (sel) => headers.map((h, i) =>
    `<option value="${i}" ${i === sel ? 'selected' : ''}>${h || `列${i}`}</option>`).join('');
  section.innerHTML = `
    <div class="ap-col-map-notice">${colMap.uncertain ? '⚠️ 列名未能自动识别，请手动指定：' : '✅ 已自动识别列映射，如有偏差可修正：'}</div>
    <div class="ap-col-map-grid">
      <label class="ap-col-label">科目名称列
        <select id="ap-col-name">${mkOpts(colMap.nameCol)}</select>
      </label>
      <label class="ap-col-label">本期金额列
        <select id="ap-col-current">${mkOpts(colMap.currentCol >= 0 ? colMap.currentCol : 1)}</select>
      </label>
      <label class="ap-col-label">上期金额列
        <select id="ap-col-prior">${mkOpts(colMap.priorCol >= 0 ? colMap.priorCol : 2)}</select>
      </label>
    </div>
  `;
  section.hidden = false;
}

function getColMapFromUI(fallback) {
  const ni = document.getElementById('ap-col-name');
  const ci = document.getElementById('ap-col-current');
  const pi = document.getElementById('ap-col-prior');
  if (!ni || !ci || !pi) return fallback;
  return Object.assign({}, fallback, {
    nameCol:    parseInt(ni.value,  10),
    currentCol: parseInt(ci.value, 10),
    priorCol:   parseInt(pi.value,  10)
  });
}

async function handleTBFile(file) {
  _tbFile = file;
  const infoEl = document.getElementById('tb-file-info');
  const errEl  = document.getElementById('tb-error');
  infoEl.textContent = file.name;
  infoEl.hidden = false;
  errEl.hidden  = true;

  try {
    if (typeof XLSX === 'undefined') throw new Error('SheetJS 未加载');
    const ab = await file.arrayBuffer();
    const wb = XLSX.read(ab, { type: 'array', cellText: true });
    const tmpModel = [];
    wb.SheetNames.forEach(name => {
      const ws = wb.Sheets[name];
      if (!ws || !ws['!ref']) { tmpModel.push({ name, rows: [] }); return; }
      const X = _XLSX();
      const range = X.utils.decode_range(ws['!ref']);
      const rows = [];
      for (let r = range.s.r; r <= range.e.r; r++) {
        const row = [];
        for (let c = range.s.c; c <= range.e.c; c++) {
          const addr = X.utils.encode_cell({ r, c });
          const cell = ws[addr];
          row.push(cell ? { v: cell.v, w: cell.w, t: cell.t } : null);
        }
        rows.push(row);
      }
      tmpModel.push({ name, rows });
    });

    const detected = autoDetectTBColumns(tmpModel);
    _tbColMap = detected;
    // stash raw model for re-extract after manual mapping
    window._apTBModel = tmpModel;
    renderColMapPanel(detected);
    document.getElementById('ap-run-row').hidden = false;
  } catch (err) {
    errEl.textContent = '解析失败：' + err.message;
    errEl.hidden = false;
    _tbFile = null;
  }
}

function initAPDropzone() {
  const drop  = document.getElementById('drop-tb');
  const input = document.getElementById('file-tb');
  if (!drop || !input) return;

  drop.addEventListener('click', () => input.click());
  drop.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') input.click(); });
  input.addEventListener('change', () => { if (input.files[0]) handleTBFile(input.files[0]); });

  drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('drag-over'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('drag-over'));
  drop.addEventListener('drop', e => {
    e.preventDefault(); drop.classList.remove('drag-over');
    if (e.dataTransfer.files[0]) handleTBFile(e.dataTransfer.files[0]);
  });
}

function runAPAnalysis() {
  const statusEl = document.getElementById('ap-status');
  statusEl.textContent = '分析中…';

  try {
    const finalColMap = getColMapFromUI(_tbColMap);
    _tbAccounts  = extractTBAccounts(window._apTBModel, finalColMap);
    if (_tbAccounts.length === 0) throw new Error('未能解析到有效科目行，请检查列映射');

    _apVariances = calcVariances(_tbAccounts);
    _apRatios    = calcFinancialRatios(_tbAccounts);
    const industryGM = parsePctInput(document.getElementById('ap-industry-margin')?.value);
    _apAnomalies = detectAPAnomalies(_tbAccounts, _apRatios, industryGM);

    renderAPResults();
    statusEl.textContent = `✅ 分析完成：${_tbAccounts.length} 个科目，${_apAnomalies.length} 条预警`;
    document.getElementById('ap-results-section').hidden = false;
  } catch (err) {
    statusEl.textContent = '❌ ' + err.message;
  }
}

function renderAPResults() {
  renderVariancesTable();
  renderRatiosTable();
  renderAnomalyAlerts();
  const countEl = document.getElementById('ap-alert-count');
  if (countEl) countEl.textContent = _apAnomalies.length > 0 ? _apAnomalies.length : '';
}

function renderVariancesTable() {
  const el = document.getElementById('ap-changes-content');
  if (!el) return;
  if (_apVariances.length === 0) {
    el.innerHTML = '<div class="ap-empty">无数据</div>'; return;
  }
  const threshold = AP_THRESHOLDS.changeAlert;
  let html = `<div class="ap-table-wrap"><table class="ap-table">
    <thead><tr><th>科目名称</th><th class="ap-num">本期</th><th class="ap-num">上期</th><th class="ap-num">变动额</th><th class="ap-num">变动率</th></tr></thead><tbody>`;
  _apVariances.forEach(v => {
    const isAlert = v.changeRate != null && Math.abs(v.changeRate) >= threshold;
    const rowCls  = isAlert ? ' class="ap-row-alert"' : '';
    const rateCls = isAlert ? ' class="ap-rate-alert"' : (v.changeRate != null && v.changeRate > 0 ? ' class="ap-pos"' : ' class="ap-neg"');
    html += `<tr${rowCls}>
      <td>${esc(v.name)}${isAlert ? ' <span class="ap-badge ap-badge-alert">波动</span>' : ''}</td>
      <td class="ap-num">${fmtAmount(v.current)}</td>
      <td class="ap-num">${fmtAmount(v.prior)}</td>
      <td class="ap-num ${v.change >= 0 ? 'ap-pos' : 'ap-neg'}">${fmtAmount(v.change)}</td>
      <td class="ap-num"${rateCls}>${v.changeRate != null ? fmtPct(v.changeRate) : '—'}</td>
    </tr>`;
  });
  html += `</tbody></table></div>
  <div class="ap-table-note">变动率绝对值 ≥ ${(threshold*100).toFixed(0)}% 的科目标为重大波动。共 ${_apVariances.length} 个科目。</div>`;
  el.innerHTML = html;
}

function renderRatiosTable() {
  const el = document.getElementById('ap-ratios-content');
  if (!el) return;
  if (_apRatios.length === 0) {
    el.innerHTML = '<div class="ap-empty">未能从TB中识别出足够的财务科目以计算比率。请确认TB含有：营业收入、营业成本、净利润、应收账款、存货、流动资产/负债、总资产/负债等科目。</div>';
    return;
  }
  const CATS = { grossMargin:'盈利能力', netMargin:'盈利能力', arTurnover:'营运能力', arDays:'营运能力', invTurnover:'营运能力', invDays:'营运能力', assetTurnover:'营运能力', currentRatio:'偿债能力', quickRatio:'偿债能力', debtRatio:'偿债能力', expenseRate:'盈利能力' };
  let lastCat = null;
  let html = `<div class="ap-table-wrap"><table class="ap-table">
    <thead><tr><th>指标</th><th>公式</th><th class="ap-num">本期</th><th class="ap-num">上期</th><th class="ap-num">变动</th></tr></thead><tbody>`;
  _apRatios.forEach(r => {
    const cat = CATS[r.key] || '';
    if (cat !== lastCat) {
      html += `<tr><td colspan="5" style="background:var(--bg-alt,#f5f5f5);font-weight:600;padding:4px 8px">${cat}</td></tr>`;
      lastCat = cat;
    }
    const diff = (r.cur != null && r.pri != null) ? r.cur - r.pri : null;
    const diffStr = diff != null ? `${diff >= 0 ? '+' : ''}${fmt2(diff)}${r.unit === '%' ? ' pp' : ''}` : '—';
    html += `<tr>
      <td><span class="ap-ratio-name">${esc(r.name)}</span></td>
      <td><span class="ap-ratio-formula">${esc(r.formula)}</span></td>
      <td class="ap-num">${r.cur != null ? fmt2(r.cur) + r.unit : '—'}</td>
      <td class="ap-num">${r.pri != null ? fmt2(r.pri) + r.unit : '—'}</td>
      <td class="ap-num ${diff != null ? (diff < 0 && r.key !== 'debtRatio' && r.key !== 'arDays' && r.key !== 'invDays' ? 'ap-neg' : diff > 0 && (r.key === 'debtRatio' || r.key === 'arDays' || r.key === 'invDays') ? 'ap-neg' : 'ap-pos') : ''}">${diffStr}</td>
    </tr>`;
  });
  html += '</tbody></table></div>';
  el.innerHTML = html;
}

function renderAnomalyAlerts() {
  const el = document.getElementById('ap-alerts-content');
  if (!el) return;
  if (_apAnomalies.length === 0) {
    el.innerHTML = '<div class="ap-empty ap-empty-ok">✅ 未检测到规则性异常预警</div>'; return;
  }
  let html = '';
  _apAnomalies.forEach(a => {
    const pushed = _apPushedIds.has(a.id);
    html += `<div class="ap-alert-card ap-alert-${a.severity}" id="ap-card-${a.id}">
      <div class="ap-alert-header">
        <span class="ap-badge ap-badge-alert">【${a.severity}】</span>
        <span class="ap-alert-rule">${esc(a.rule)}</span>
        <button class="ap-btn-push" data-ap-id="${a.id}" ${pushed ? 'disabled' : ''}>
          ${pushed ? '✅ 已加入问题清单' : '➕ 加入问题清单'}
        </button>
      </div>
      <div class="ap-alert-detail">${esc(a.detail)}</div>
      <div class="ap-alert-meaning">审计关注：${esc(a.meaning)}</div>
    </div>`;
  });
  el.innerHTML = html;

  el.querySelectorAll('.ap-btn-push').forEach(btn => {
    btn.addEventListener('click', () => {
      pushAPFinding(btn.dataset.apId);
    });
  });
}

function pushAPFinding(apId) {
  const a = _apAnomalies.find(x => x.id === apId);
  if (!a || _apPushedIds.has(apId)) return;
  _apPushedIds.add(apId);

  const finding = {
    id: 'AP' + (++_apFindingSeq),
    source: 'ap',
    severity: a.severity,
    category: '分析性程序',
    title: a.rule,
    detail: a.detail,
    suggestion: a.meaning,
    loc: '分析性程序'
  };

  _ruleFindings.push(finding);
  renderFindings(_ruleFindings, _aiResult ? _aiResult.findings : []);
  updateStatusSummary();
  initMisstatements();

  // update button in alerts panel
  const btn = document.querySelector(`.ap-btn-push[data-ap-id="${apId}"]`);
  if (btn) { btn.textContent = '✅ 已加入问题清单'; btn.disabled = true; }
}

function initAPTabs() {
  const tabBar = document.getElementById('ap-tabs');
  if (!tabBar) return;
  tabBar.addEventListener('click', e => {
    const t = e.target.closest('[data-ap-tab]');
    if (!t) return;
    switchAPTab(t.dataset.apTab);
  });
}

function switchAPTab(name) {
  document.querySelectorAll('.ap-tab').forEach(t =>
    t.classList.toggle('ap-tab-active', t.dataset.apTab === name));
  const panels = { changes: 'ap-panel-changes', ratios: 'ap-panel-ratios', alerts: 'ap-panel-alerts' };
  Object.entries(panels).forEach(([k, id]) => {
    const el = document.getElementById(id);
    if (el) el.hidden = k !== name;
  });
}

function getAPMarkdownSection() {
  if (!_tbFile || _apVariances.length === 0) return '';
  let md = '\n## 分析性程序结果\n\n';
  md += `TB 文件：${_tbFile.name}，共解析 ${_tbAccounts.length} 个科目。\n\n`;

  if (_apRatios.length > 0) {
    md += '### 关键财务比率\n\n';
    md += '| 指标 | 公式 | 本期 | 上期 | 变动 |\n|------|------|------|------|------|\n';
    _apRatios.forEach(r => {
      const diff = (r.cur != null && r.pri != null) ? r.cur - r.pri : null;
      md += `| ${r.name} | ${r.formula} | ${r.cur != null ? fmt2(r.cur) + r.unit : '—'} | ${r.pri != null ? fmt2(r.pri) + r.unit : '—'} | ${diff != null ? (diff >= 0 ? '+' : '') + fmt2(diff) : '—'} |\n`;
    });
    md += '\n';
  }

  if (_apAnomalies.length > 0) {
    md += '### 异常预警\n\n';
    _apAnomalies.forEach((a, i) => {
      md += `**${i+1}. [${a.severity}] ${a.rule}**\n\n`;
      md += `数据：${a.detail}\n\n`;
      md += `审计关注：${a.meaning}\n\n`;
    });
  } else {
    md += '### 异常预警\n\n未检测到规则性异常。\n\n';
  }

  const alerts = _apVariances.filter(v => v.changeRate != null && Math.abs(v.changeRate) >= AP_THRESHOLDS.changeAlert);
  if (alerts.length > 0) {
    md += `### 重大波动科目（变动率 ≥ ${(AP_THRESHOLDS.changeAlert*100).toFixed(0)}%）\n\n`;
    md += '| 科目 | 本期 | 上期 | 变动额 | 变动率 |\n|------|------|------|--------|--------|\n';
    alerts.forEach(v => {
      md += `| ${v.name} | ${fmtAmount(v.current)} | ${fmtAmount(v.prior)} | ${fmtAmount(v.change)} | ${fmtPct(v.changeRate)} |\n`;
    });
    md += '\n';
  }
  return md;
}

// ─── 会计分录测试（JET）— UI / 事件 ──────────────────────────────────────────────

const JET_FIELD_LABELS = {
  date: '记账日期', voucherNo: '凭证号', summary: '摘要', subjectCode: '科目编码',
  subjectName: '科目名称', debit: '借方金额', credit: '贷方金额',
  preparer: '制单人', reviewer: '审核人', voucherType: '凭证类型', timestamp: '录入时间戳'
};
const JET_REQUIRED_FIELDS = ['date', 'voucherNo', 'debit', 'credit'];
const JET_OPTIONAL_FIELDS = ['summary', 'subjectCode', 'subjectName', 'preparer', 'reviewer', 'voucherType', 'timestamp'];

function renderJETColMapPanel(colMap) {
  const section = document.getElementById('jet-col-map-section');
  if (!section) return;
  const headers = (colMap.headers || []).map(esc);
  const mkOpts = (sel, optional) => {
    let html = optional ? `<option value="-1" ${sel === -1 ? 'selected' : ''}>（无此列）</option>` : '';
    html += headers.map((h, i) => `<option value="${i}" ${i === sel ? 'selected' : ''}>${h || `列${i}`}</option>`).join('');
    return html;
  };
  const fieldRow = (field, optional) => `
    <label class="ap-col-label">${JET_FIELD_LABELS[field]}${optional ? '' : ' *'}
      <select id="jet-col-${field}">${mkOpts(colMap[field] != null ? colMap[field] : -1, optional)}</select>
    </label>`;
  section.innerHTML = `
    <div class="ap-col-map-notice">${colMap.uncertain ? '⚠️ 列名未能自动识别，请手动指定（* 为必填）：' : '✅ 已自动识别列映射，如有偏差可修正（* 为必填）：'}</div>
    <div class="ap-col-map-grid">
      ${JET_REQUIRED_FIELDS.map(f => fieldRow(f, false)).join('')}
      ${JET_OPTIONAL_FIELDS.map(f => fieldRow(f, true)).join('')}
    </div>
  `;
  section.hidden = false;
}

function getJETColMapFromUI(fallback) {
  const allFields = [...JET_REQUIRED_FIELDS, ...JET_OPTIONAL_FIELDS];
  const result = Object.assign({}, fallback);
  let allFound = true;
  allFields.forEach(f => {
    const el = document.getElementById('jet-col-' + f);
    if (el) result[f] = parseInt(el.value, 10);
    else allFound = false;
  });
  return allFound ? result : fallback;
}

async function handleJETFile(file) {
  _jetFile = file;
  const infoEl = document.getElementById('jet-file-info');
  const errEl  = document.getElementById('jet-error');
  infoEl.textContent = file.name;
  infoEl.hidden = false;
  errEl.hidden  = true;

  try {
    if (typeof XLSX === 'undefined') throw new Error('SheetJS 未加载');
    const ab = await file.arrayBuffer();
    const wb = XLSX.read(ab, { type: 'array', cellText: true });
    const tmpModel = [];
    wb.SheetNames.forEach(name => {
      const ws = wb.Sheets[name];
      if (!ws || !ws['!ref']) { tmpModel.push({ name, rows: [] }); return; }
      const X = _XLSX();
      const range = X.utils.decode_range(ws['!ref']);
      const rows = [];
      for (let r = range.s.r; r <= range.e.r; r++) {
        const row = [];
        for (let c = range.s.c; c <= range.e.c; c++) {
          const addr = X.utils.encode_cell({ r, c });
          const cell = ws[addr];
          row.push(cell ? { v: cell.v, w: cell.w, t: cell.t } : null);
        }
        rows.push(row);
      }
      tmpModel.push({ name, rows });
    });

    const detected = autoDetectJETColumns(tmpModel);
    _jetColMap = detected;
    window._jetModel = tmpModel;
    renderJETColMapPanel(detected);
    document.getElementById('jet-run-row').hidden = false;
  } catch (err) {
    errEl.textContent = '解析失败：' + err.message;
    errEl.hidden = false;
    _jetFile = null;
  }
}

function initJETDropzone() {
  const drop  = document.getElementById('drop-jet');
  const input = document.getElementById('file-jet');
  if (!drop || !input) return;

  drop.addEventListener('click', () => input.click());
  drop.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') input.click(); });
  input.addEventListener('change', () => { if (input.files[0]) handleJETFile(input.files[0]); });

  drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('drag-over'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('drag-over'));
  drop.addEventListener('drop', e => {
    e.preventDefault(); drop.classList.remove('drag-over');
    if (e.dataTransfer.files[0]) handleJETFile(e.dataTransfer.files[0]);
  });
}

function parseJETPeriodEndInput() {
  const el = document.getElementById('jet-period-end');
  const s = el ? el.value.trim() : '';
  if (!s) return null;
  const m = s.match(/(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  return isNaN(d.getTime()) ? null : d;
}

function parseJETSensitiveNames() {
  const el = document.getElementById('jet-sensitive-names');
  const s = el ? el.value.trim() : '';
  if (!s) return [];
  return s.split(/[,，、\s]+/).filter(Boolean);
}

function runJETAnalysis() {
  const statusEl = document.getElementById('jet-status');
  statusEl.textContent = '分析中…';

  try {
    const finalColMap = getJETColMapFromUI(_jetColMap);
    if (finalColMap.date < 0 || finalColMap.voucherNo < 0 || finalColMap.debit < 0 || finalColMap.credit < 0 ||
        (finalColMap.subjectName < 0 && finalColMap.subjectCode < 0)) {
      throw new Error('必填列缺失：请确认记账日期、凭证号、借方金额、贷方金额，以及科目名称/科目编码至少一项已指定');
    }
    _jetEntries = extractJETEntries(window._jetModel, finalColMap);
    if (_jetEntries.length === 0) throw new Error('未能解析到有效分录行，请检查列映射');

    const opts = {
      periodEndDate:   parseJETPeriodEndInput(),
      perfMateriality: _perfMateriality,
      sensitiveNames:  parseJETSensitiveNames()
    };
    _jetRuleHits = detectJETAnomalies(_jetEntries, opts);
    const agg = buildJETFlaggedEntries(_jetRuleHits);
    _jetFlagged       = agg.flagged;
    _jetAggregateOnly = agg.aggregateOnly;
    _jetSummaryStats  = getJETSummaryStats(_jetRuleHits, _jetEntries.length);
    _jetPushedIds = new Set();

    renderJETResults();
    statusEl.textContent = `✅ 分析完成：${_jetEntries.length} 条分录，${_jetFlagged.length} 条异常分录，${_jetRuleHits.length} 次规则命中`;
    document.getElementById('jet-results-section').hidden = false;
  } catch (err) {
    statusEl.textContent = '❌ ' + err.message;
  }
}

function renderJETResults() {
  renderJETSummaryPanel();
  renderJETFindingsTable();
  const countEl = document.getElementById('jet-alert-count');
  if (countEl) countEl.textContent = _jetFlagged.length > 0 ? _jetFlagged.length : '';
}

function renderJETSummaryPanel() {
  const el = document.getElementById('jet-summary-content');
  if (!el || !_jetSummaryStats) return;
  const s = _jetSummaryStats;
  let html = `<div class="ap-table-wrap"><table class="ap-table">
    <thead><tr><th>指标</th><th class="ap-num">数值</th></tr></thead><tbody>
    <tr><td>总分录数</td><td class="ap-num">${s.totalEntries}</td></tr>
    <tr><td>命中异常的分录数</td><td class="ap-num">${s.flaggedCount}</td></tr>
    <tr><td>规则命中总次数</td><td class="ap-num">${s.totalHits}</td></tr>`;
  Object.keys(s.dimCounts).forEach(dim => {
    html += `<tr><td>├ ${dim}维度</td><td class="ap-num">${s.dimCounts[dim]}</td></tr>`;
  });
  html += '</tbody></table></div>';

  if (_jetAggregateOnly.length > 0) {
    html += '<div class="ap-table-note">聚合级发现（不对应单一分录行）：</div>';
    _jetAggregateOnly.forEach(a => {
      html += `<div class="ap-alert-card ap-alert-${a.severity}">
        <div class="ap-alert-header"><span class="ap-badge ap-badge-alert">【${a.severity}】</span><span class="ap-alert-rule">${esc(a.rule)}</span></div>
        <div class="ap-alert-detail">${esc(a.detail)}</div>
        <div class="ap-alert-meaning">审计关注：${esc(a.meaning)}</div>
      </div>`;
    });
  }
  el.innerHTML = html;
}

function renderJETFindingsTable() {
  const el = document.getElementById('jet-findings-content');
  if (!el) return;
  if (_jetFlagged.length === 0) {
    el.innerHTML = '<div class="ap-empty ap-empty-ok">✅ 未检测到异常分录</div>';
    return;
  }

  const dims = [...new Set(_jetRuleHits.map(h => h.dimension))];
  let html = `<div class="jet-filter-bar">
    <label>维度筛选：<select id="jet-filter-dim"><option value="">全部</option>${dims.map(d => `<option value="${esc(d)}">${esc(d)}</option>`).join('')}</select></label>
    <label>科目：<input type="text" id="jet-filter-subject" placeholder="按科目名称筛选"></label>
    <label>最低金额：<input type="number" id="jet-filter-amount" placeholder="0" min="0"></label>
  </div>`;

  html += `<div class="ap-table-wrap"><table class="ap-table jet-findings-table">
    <thead><tr><th>凭证号</th><th>日期</th><th>摘要</th><th>科目</th><th class="ap-num">借方</th><th class="ap-num">贷方</th><th>命中规则</th><th>审计关注</th><th></th></tr></thead><tbody>`;
  _jetFlagged.forEach(rec => {
    const e = rec.entry;
    const pushed = _jetPushedIds.has(e.rowIndex);
    const ruleBadges = rec.rules.map(r =>
      `<span class="ap-badge ap-badge-alert" title="${esc(r.detail)}">${esc(r.rule)}</span>`).join(' ');
    const meanings = [...new Set(rec.rules.map(r => r.meaning))].join(' ');
    html += `<tr data-dim="${esc(rec.rules.map(r => r.dimension).join('|'))}" data-subject="${esc(e.subjectName)}" data-amount="${rec.amount}">
      <td>${esc(e.voucherNo)}</td>
      <td>${esc(e.dateText)}</td>
      <td>${esc(e.summary || '（空）')}</td>
      <td>${esc(e.subjectName)}</td>
      <td class="ap-num">${e.debit ? fmtAmount(e.debit) : ''}</td>
      <td class="ap-num">${e.credit ? fmtAmount(e.credit) : ''}</td>
      <td>${ruleBadges}</td>
      <td class="ap-alert-meaning">${esc(meanings.length > 60 ? meanings.slice(0, 60) + '…' : meanings)}</td>
      <td><button class="btn-ghost btn-sm jet-btn-push" data-row="${e.rowIndex}" ${pushed ? 'disabled' : ''}>${pushed ? '✅ 已加入' : '➕ 加入清单'}</button></td>
    </tr>`;
  });
  html += `</tbody></table></div>
  <div class="ap-table-note">按命中规则数、金额降序排列。共 ${_jetFlagged.length} 条异常分录。</div>`;
  el.innerHTML = html;

  el.querySelectorAll('.jet-btn-push').forEach(btn => {
    btn.addEventListener('click', () => pushJETFinding(parseInt(btn.dataset.row, 10)));
  });
  const dimSel = el.querySelector('#jet-filter-dim');
  const subjInp = el.querySelector('#jet-filter-subject');
  const amtInp = el.querySelector('#jet-filter-amount');
  const applyJETTableFilter = () => {
    const dim = dimSel.value, subj = subjInp.value.trim(), minAmt = parseFloat(amtInp.value) || 0;
    el.querySelectorAll('.jet-findings-table tbody tr').forEach(tr => {
      const dims2 = (tr.dataset.dim || '').split('|');
      const show = (!dim || dims2.includes(dim)) &&
                   (!subj || (tr.dataset.subject || '').includes(subj)) &&
                   (Number(tr.dataset.amount) >= minAmt);
      tr.hidden = !show;
    });
  };
  if (dimSel) dimSel.addEventListener('change', applyJETTableFilter);
  if (subjInp) subjInp.addEventListener('input', applyJETTableFilter);
  if (amtInp) amtInp.addEventListener('input', applyJETTableFilter);
}

function pushJETFinding(rowIndex) {
  if (_jetPushedIds.has(rowIndex)) return;
  const rec = _jetFlagged.find(r => r.entry.rowIndex === rowIndex);
  if (!rec) return;
  _jetPushedIds.add(rowIndex);

  const e = rec.entry;
  const ruleNames = rec.rules.map(r => r.rule).join('、');
  const details = rec.rules.map(r => `[${r.rule}] ${r.detail}`).join('\n');
  const meanings = [...new Set(rec.rules.map(r => r.meaning))].join(' ');

  const finding = {
    id: 'JETF' + (++_jetFindingSeq),
    source: 'jet',
    severity: rec.maxSeverity,
    category: '会计分录测试',
    title: `凭证 ${e.voucherNo}｜${e.subjectName}｜命中：${ruleNames}`,
    detail: details,
    suggestion: meanings,
    loc: '会计分录测试',
    amount: rec.amount
  };

  _ruleFindings.push(finding);
  renderFindings(_ruleFindings, _aiResult ? _aiResult.findings : []);
  updateStatusSummary();
  initMisstatements();

  const btn = document.querySelector(`.jet-btn-push[data-row="${rowIndex}"]`);
  if (btn) { btn.textContent = '✅ 已加入'; btn.disabled = true; }
}

function initJETTabs() {
  const tabBar = document.getElementById('jet-tabs');
  if (!tabBar) return;
  tabBar.addEventListener('click', e => {
    const t = e.target.closest('[data-jet-tab]');
    if (!t) return;
    switchJETTab(t.dataset.jetTab);
  });
}

function switchJETTab(name) {
  document.querySelectorAll('.jet-tab').forEach(t =>
    t.classList.toggle('ap-tab-active', t.dataset.jetTab === name));
  const panels = { findings: 'jet-panel-findings', summary: 'jet-panel-summary' };
  Object.entries(panels).forEach(([k, id]) => {
    const p = document.getElementById(id);
    if (p) p.hidden = k !== name;
  });
}

function getJETMarkdownSection() {
  if (!_jetFile || !_jetSummaryStats) return '';
  let md = '\n## 会计分录测试（JET）结果\n\n';
  md += `序时账文件：${_jetFile.name}，共解析 ${_jetSummaryStats.totalEntries} 条分录。\n\n`;
  md += `### 汇总统计\n\n`;
  md += `- 命中异常的分录数：${_jetSummaryStats.flaggedCount}\n`;
  md += `- 规则命中总次数：${_jetSummaryStats.totalHits}\n`;
  Object.keys(_jetSummaryStats.dimCounts).forEach(dim => {
    md += `  - ${dim}维度：${_jetSummaryStats.dimCounts[dim]}\n`;
  });
  md += '\n';

  if (_jetFlagged.length > 0) {
    md += '### 异常凭证清单\n\n';
    md += '| 凭证号 | 日期 | 摘要 | 科目 | 借方 | 贷方 | 命中规则 |\n|------|------|------|------|------|------|------|\n';
    _jetFlagged.forEach(rec => {
      const e = rec.entry;
      md += `| ${e.voucherNo} | ${e.dateText} | ${e.summary || '（空）'} | ${e.subjectName} | ${e.debit ? fmtAmount(e.debit) : ''} | ${e.credit ? fmtAmount(e.credit) : ''} | ${rec.rules.map(r => r.rule).join('、')} |\n`;
    });
    md += '\n';
  }
  if (_jetAggregateOnly.length > 0) {
    md += '### 聚合级发现\n\n';
    _jetAggregateOnly.forEach((a, i) => {
      md += `**${i + 1}. [${a.severity}] ${a.rule}**\n\n${a.detail}\n\n审计关注：${a.meaning}\n\n`;
    });
  }
  return md;
}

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

  // Materiality inputs: auto-save + cascade display on change
  ['input-materiality', 'input-perf-materiality', 'input-trivial-materiality'].forEach(id => {
    const el = document.getElementById(id);
    if (el) {
      el.addEventListener('input',  () => { updateMatCascadeDisplay(); saveMaterialityToStorage(); });
      el.addEventListener('change', () => { updateMatCascadeDisplay(); saveMaterialityToStorage(); });
    }
  });

  // 手动添加错报行
  const addMsBtn = document.getElementById('btn-add-misstatement');
  if (addMsBtn) addMsBtn.addEventListener('click', addManualMisstatement);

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

  // AP 模块
  initAPDropzone();
  initAPTabs();
  const runAPBtn = document.getElementById('btn-run-ap');
  if (runAPBtn) runAPBtn.addEventListener('click', runAPAnalysis);

  // JET 模块
  initJETDropzone();
  initJETTabs();
  const runJETBtn = document.getElementById('btn-run-jet');
  if (runJETBtn) runJETBtn.addEventListener('click', runJETAnalysis);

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

    // 读取并保存三级重要性
    const mat = getMaterialityValues();
    _overallMateriality = mat.overall;
    _materialityLevel   = mat.overall;  // 兼容旧引用
    _perfMateriality    = mat.performance;
    _trivialMateriality = mat.trivial;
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
  initMisstatements();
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

  // 已识别错报汇总（快速预览，详见错报汇总表）
  const errorTotalEl = document.getElementById('error-total-row');
  if (errorTotalEl) {
    const withAmount = all.filter(f => typeof f.amount === 'number');
    if (withAmount.length > 0 && _overallMateriality) {
      const totalErr = withAmount.reduce((s, f) => s + f.amount, 0);
      const exceeded = totalErr >= _overallMateriality;
      errorTotalEl.innerHTML = `<span class="err-total-label">已识别错报初步合计：</span>`
        + `<strong class="${exceeded ? 'err-exceeded' : ''}">${fmtAmount(totalErr)}</strong>`
        + ` / 整体重要性 ${fmtAmount(_overallMateriality)}`
        + (exceeded ? `<span class="err-badge-major">累计超过整体重要性</span>` : `<span class="err-badge-ok">未超过整体重要性</span>`);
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
    // Feature 1: 三级重要性判断
    let effSev = f.severity;
    let matTag = '';
    if (typeof f.amount === 'number') {
      if (_trivialMateriality != null && f.amount < _trivialMateriality) {
        matTag = `<span class="mat-label mat-trivial">明显微小·不累计</span>`;
      } else if (_perfMateriality != null) {
        if (f.amount >= _perfMateriality) {
          if (SEV_RANK[effSev] > SEV_RANK['高']) effSev = '高';
          matTag = `<span class="mat-label mat-major">重大·必调</span>`;
        } else {
          matTag = `<span class="mat-label mat-aggregate">未达执行重要性·需汇总</span>`;
        }
      }
    }

    // Feature 4: 复核状态
    const status = loadFindingStatus(f);
    const statusClass = status === 'handled' ? 'finding-handled' : status === 'na' ? 'finding-na' : '';

    // Feature 2: 底稿位置按钮
    const cellLoc = parseCellLoc(f);
    const srcLabel = f.source === 'rule' ? '规则引擎' : f.source === 'ap' ? '分析性程序' : f.source === 'jet' ? '会计分录测试' : 'AI';
    const ctxBtn = (f.source === 'rule' && cellLoc)
      ? `<button class="btn-ctx">查看底稿位置 ▾</button>`
      : '';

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
        <span class="card-source">${srcLabel}</span>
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
    else if (filter === 'src-ap') show = card.dataset.source === 'ap';
    else if (filter === 'src-jet') show = card.dataset.source === 'jet';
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
  initMisstatements(); // 合并 AI 新增的有金额 findings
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

  md += '\n' + getMisstatementsMarkdown();
  md += getAPMarkdownSection();
  md += getJETMarkdownSection();
  downloadFile(md, `审计自查报告_${datestamp()}.md`, 'text/markdown');
}

function exportJSON() {
  const msData = computeMisstatementsData();
  const data = {
    generated: new Date().toISOString(),
    workpaper: _wpFile ? _wpFile.name : null,
    requirements: _reqFile ? _reqFile.name : null,
    materiality: {
      overall:     _overallMateriality,
      performance: _perfMateriality,
      trivial:     _trivialMateriality
    },
    summary: {
      high: [..._ruleFindings, ...(_aiResult ? _aiResult.findings : [])].filter(f => f.severity === '高').length,
      mid: [..._ruleFindings, ...(_aiResult ? _aiResult.findings : [])].filter(f => f.severity === '中').length,
      low: [..._ruleFindings, ...(_aiResult ? _aiResult.findings : [])].filter(f => f.severity === '低').length
    },
    conformance: _aiResult ? _aiResult.conformance : [],
    ruleFindings: _ruleFindings.map(f => Object.assign({}, f, { reviewStatus: loadFindingStatus(f) })),
    aiFindings: (_aiResult ? _aiResult.findings : []).map(f => Object.assign({}, f, { reviewStatus: loadFindingStatus(f) })),
    misstatements: {
      items:            _misstatements,
      correctedTotal:   msData.correctedTotal,
      uncorrectedTotal: msData.uncorrectedTotal,
      highEstimate:     msData.highEstimate,
      lowEstimate:      msData.lowEstimate,
      netProfit:        msData.netProfit,
      reclassify:       msData.reclassify,
      trivialCount:     msData.trivialCount
    },
    apAnalysis: _tbFile ? {
      tbFile:      _tbFile.name,
      accountCount: _tbAccounts.length,
      ratios:      _apRatios,
      anomalies:   _apAnomalies,
      majorChanges: _apVariances.filter(v => v.changeRate != null && Math.abs(v.changeRate) >= AP_THRESHOLDS.changeAlert)
    } : null,
    jetAnalysis: (_jetFile && _jetSummaryStats) ? {
      jetFile:        _jetFile.name,
      entryCount:     _jetSummaryStats.totalEntries,
      flaggedCount:   _jetSummaryStats.flaggedCount,
      dimCounts:      _jetSummaryStats.dimCounts,
      flaggedEntries: _jetFlagged.map(rec => ({
        voucherNo: rec.entry.voucherNo, date: rec.entry.dateText, summary: rec.entry.summary,
        subjectName: rec.entry.subjectName, debit: rec.entry.debit, credit: rec.entry.credit,
        rules: rec.rules.map(r => r.rule), severity: rec.maxSeverity
      })),
      aggregateFindings: _jetAggregateOnly
    } : null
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
