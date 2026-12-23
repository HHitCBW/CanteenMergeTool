// CanteenMergeTool v1.3.8-beta — 双模式前端交互控制器（食堂合并 Stable + 通用规则驱动分类 Beta）
const CATS = window.APP_CATS;
const CAT_COLORS = window.APP_CAT_COLORS;
const PALETTES = window.APP_PALETTES;

let appState = {
  theme: 'claude',
  dark: false,
  mode: 'canteen', // 'canteen' | 'general'
  srcPath: '',
  tgtPath: '',
  lastOutPath: '',
  running: false,
  counts: { '蔬菜类':0, '肉类':0, '米面粮油调料类':0, '易耗品类':0, '水果酸奶酒水':0 },
  amounts: { '蔬菜类':0, '肉类':0, '米面粮油调料类':0, '易耗品类':0, '水果酸奶酒水':0 },
  customRules: {},
  profileRules: {},
  profiles: [],
  activeProfileId: 'office',
  editorProfileId: 'office',
  history: [],
  generalHistory: [],
  pendingUnknown: [],
  tempManual: {},
  activeDupPolicy: 'ask',
  // 通用模式状态
  genPath: '',
  genInfo: null,
  genPreview: null,
  genOverrides: {},
  genFilter: 'all',
  genLastOutPath: ''
};

function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}

let toastTimer = null;
function showToast(msg) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.remove('show'), 2500);
}

function getProfileById(pid) {
  return (appState.profiles || []).find(p => p.id === pid) || (appState.profiles || [])[0] || null;
}

function applyTheme() {
  const t = PALETTES[appState.theme] || PALETTES.claude;
  const p = appState.dark ? t.dark : t.light;
  const r = document.documentElement.style;
  r.setProperty('--bg', p.bg);
  r.setProperty('--surface', p.surface);
  r.setProperty('--stroke', p.stroke);
  r.setProperty('--navy', p.navy);
  r.setProperty('--ink', p.ink);
  r.setProperty('--muted', p.muted);
  r.setProperty('--accent', p.accent);
  r.setProperty('--on-primary', p.onPrimary);
  r.setProperty('--soft-bg', p.softBg);
  r.setProperty('--soft-stroke', p.softStroke);
  r.setProperty('--soft-text', p.softText);
  r.setProperty('--input-bg', p.inputBg);
  r.setProperty('--dock-bg', p.dock);
  r.setProperty('--shadow', p.shadow);
  r.setProperty('--scroll-thumb', appState.dark
    ? 'color-mix(in srgb, ' + p.muted + ' 38%, transparent)'
    : 'color-mix(in srgb, ' + p.muted + ' 32%, transparent)');
  r.setProperty('--scroll-thumb-hover', 'color-mix(in srgb, ' + p.accent + ' 72%, transparent)');
  r.colorScheme = appState.dark ? 'dark' : 'light';
  document.getElementById('btnDark').textContent = appState.dark ? '🌙 深色' : '☀️ 浅色';
  renderThemeGrid();
}

function renderThemeGrid() {
  const el = document.getElementById('themeGrid');
  el.innerHTML = Object.keys(PALETTES).map(id => {
    const t = PALETTES[id];
    const p = appState.dark ? t.dark : t.light;
    return `<button class="theme-card ${appState.theme===id?'active':''}" data-theme="${esc(id)}">
      <div class="swatch-row">
        <span class="swatch" style="background:${p.bg}"></span>
        <span class="swatch" style="background:${p.surface}"></span>
        <span class="swatch" style="background:${p.accent}"></span>
      </div>
      <div class="theme-name">${esc(t.name)}</div>
      <div class="theme-tag">${esc(t.tag)}</div>
    </button>`;
  }).join('');
}

function persistPrefs() {
  if (window.pywebview) {
    window.pywebview.api.save_ui_pref(appState.theme, appState.dark, appState.mode, appState.activeProfileId);
  }
}

function selectTheme(id) {
  appState.theme = id;
  applyTheme();
  persistPrefs();
}

function toggleDark() {
  appState.dark = !appState.dark;
  applyTheme();
  persistPrefs();
}

function switchMode(mode) {
  appState.mode = mode === 'general' ? 'general' : 'canteen';
  document.getElementById('btnModeCanteen').classList.toggle('active', appState.mode === 'canteen');
  document.getElementById('btnModeGeneral').classList.toggle('active', appState.mode === 'general');
  document.getElementById('panelCanteen').style.display = appState.mode === 'canteen' ? '' : 'none';
  document.getElementById('panelGeneral').style.display = appState.mode === 'general' ? '' : 'none';
  document.getElementById('brandSub').textContent = appState.mode === 'general'
    ? '通用 Excel 自动分类（Beta）· 纯离线规则引擎 · 冲突与未匹配 100% 可追溯'
    : '采购清单 → 配送分析表自动归类合并 · 食堂 Stable 核心完整兼容';
  switchTab('work');
  persistPrefs();
}

function switchTab(id) {
  document.querySelectorAll('.view').forEach(v => v.classList.remove('active'));
  document.getElementById('v-' + id).classList.add('active');
  document.querySelectorAll('.dock-btn').forEach(b => b.classList.toggle('active', b.dataset.tab === id));
}

function setStatus(text, kind) {
  document.getElementById('statusText').textContent = text;
  const dot = document.getElementById('statusDot');
  dot.className = 'dot' + (kind === 'busy' ? ' busy' : (kind === 'err' ? ' err' : ''));
}

function appendLog(line) {
  const box = document.getElementById('logBox');
  box.textContent += (box.textContent ? '\n' : '') + line;
  box.scrollTop = box.scrollHeight;
}

// ==================== 食堂模式渲染与合并逻辑 ====================
function renderCategories() {
  const total = CATS.reduce((s, c) => s + (appState.counts[c] || 0), 0);
  document.getElementById('totalRowPill').textContent = total + ' 条';
  const maxC = Math.max(1, ...CATS.map(c => appState.counts[c] || 0));
  document.getElementById('catList').innerHTML = CATS.map((cat, i) => {
    const cnt = appState.counts[cat] || 0;
    const amt = appState.amounts[cat] || 0;
    const pct = total > 0 ? Math.max(cnt > 0 ? 6 : 0, Math.round((cnt / maxC) * 100)) : 0;
    return `<div class="cat-item">
      <div class="cat-top">
        <div class="cat-name"><span class="cat-dot" style="background:${CAT_COLORS[i]}"></span>${esc(cat)}</div>
        <div class="cat-num">${cnt} 条${amt > 0 ? `<span class="cat-amt">¥${amt.toLocaleString('zh-CN',{minimumFractionDigits:2,maximumFractionDigits:2})}</span>` : ''}</div>
      </div>
      <div class="cat-bar"><div class="cat-bar-fill" style="width:${pct}%;background:${CAT_COLORS[i]}"></div></div>
    </div>`;
  }).join('');
}

function renderDashboard() {
  const hist = appState.history || [];
  const ghist = appState.generalHistory || [];
  const totalRuns = hist.length;
  const totalRows = hist.reduce((s, h) => s + (h.total_rows || 0), 0);
  const totalAmt = hist.reduce((s, h) => s + (h.total_amount || 0), 0);
  document.getElementById('kpiRuns').textContent = totalRuns;
  document.getElementById('kpiRows').textContent = totalRows;
  document.getElementById('kpiGenRuns').textContent = ghist.length;
  document.getElementById('kpiAmtPill').textContent = '累计核算 ¥' + Math.round(totalAmt).toLocaleString('zh-CN');
  document.getElementById('histCountPill').textContent = totalRuns + ' 条';
  document.getElementById('genHistCountPill').textContent = ghist.length + ' 条';

  const latest = hist[0];
  const counts = latest ? (latest.counts || {}) : appState.counts;
  document.getElementById('dashLastMeta').textContent = latest
    ? `${latest.time} · 共 ${latest.total_rows} 条 · 预估 ¥${Number(latest.total_amount || 0).toLocaleString('zh-CN',{minimumFractionDigits:2,maximumFractionDigits:2})}`
    : '完成首次食堂合并后自动生成统计图表';

  const maxV = Math.max(5, ...CATS.map(c => counts[c] || 0));
  document.getElementById('dashChart').innerHTML = CATS.map((cat, i) => {
    const v = counts[cat] || 0;
    const h = v > 0 ? Math.max(8, Math.round((v / maxV) * 100)) : 4;
    const shortLbl = cat.replace('米面粮油调料类','米面调料').replace('水果酸奶酒水','水果酒水');
    return `<div class="bar-col">
      <div class="bar-val">${v > 0 ? v : ''}</div>
      <div class="bar-track"><div class="bar-fill" style="height:${h}%;background:${CAT_COLORS[i]};opacity:${v>0?1:0.22}"></div></div>
      <div class="bar-lbl">${esc(shortLbl)}</div>
    </div>`;
  }).join('');

  document.getElementById('histList').innerHTML = !hist.length
    ? '<div style="font-size:12.5px;color:var(--muted);padding:10px 0">暂无食堂合并记录。</div>'
    : hist.map((h, idx) => `
      <div class="hist-row">
        <div style="min-width:0">
          <div class="hist-title">${esc(h.out_name || h.tgt_name)}</div>
          <div class="hist-meta">${esc(h.time)} · 追加 ${h.total_rows} 条 · ¥${Number(h.total_amount||0).toFixed(2)}</div>
        </div>
        <button class="btn btn-soft btn-sm" data-hist-idx="${idx}">打开</button>
      </div>
    `).join('');

  document.getElementById('genHistList').innerHTML = !ghist.length
    ? '<div style="font-size:12.5px;color:var(--muted);padding:10px 0">暂无通用分类导出记录。</div>'
    : ghist.map((h, idx) => `
      <div class="hist-row">
        <div style="min-width:0">
          <div class="hist-title">${esc(h.out_name || h.src_name)}</div>
          <div class="hist-meta">${esc(h.time)} · ${esc(h.profile_name)} · ${h.matched}/${h.total} 已分类</div>
        </div>
        <button class="btn btn-soft btn-sm" data-ghist-idx="${idx}">打开</button>
      </div>
    `).join('');
}

function updateFileDisplay() {
  const srcEl = document.getElementById('srcPathText');
  const tgtEl = document.getElementById('tgtPathText');
  const dzSrc = document.getElementById('dzSrc');
  const dzTgt = document.getElementById('dzTgt');
  if (appState.srcPath) {
    srcEl.textContent = appState.srcPath; srcEl.classList.add('has-file'); dzSrc.classList.add('filled');
  } else {
    srcEl.textContent = '支持 .xls / .xlsx，按日期分工作表'; srcEl.classList.remove('has-file'); dzSrc.classList.remove('filled');
  }
  if (appState.tgtPath) {
    tgtEl.textContent = appState.tgtPath; tgtEl.classList.add('has-file'); dzTgt.classList.add('filled');
  } else {
    tgtEl.textContent = '需为 .xlsx，含五大品类工作表'; tgtEl.classList.remove('has-file'); dzTgt.classList.remove('filled');
  }
}

async function pickFile(kind) {
  if (!window.pywebview) return;
  const p = await window.pywebview.api.pick_file(kind);
  if (!p) return;
  if (kind === 'src') { appState.srcPath = p; updateFileDisplay(); }
  else if (kind === 'tgt') { appState.tgtPath = p; updateFileDisplay(); }
  else if (kind === 'general') { await loadGeneralFile(p); }
}

function clearAll() {
  if (appState.running) return;
  appState.srcPath = '';
  appState.tgtPath = '';
  appState.lastOutPath = '';
  appState.tempManual = {};
  appState.activeDupPolicy = 'ask';
  CATS.forEach(c => { appState.counts[c] = 0; appState.amounts[c] = 0; });
  document.getElementById('progFill').style.width = '0%';
  document.getElementById('resultBanner').classList.remove('show');
  document.getElementById('logBox').textContent = '已清空。请重新选择文件后点击「开始合并」。';
  setStatus('就绪', 'ok');
  updateFileDisplay();
  renderCategories();
}

async function startMerge(dupPolicy = 'ask', skipUnknown = false) {
  if (appState.running) return;
  if (!appState.srcPath || !appState.tgtPath) { showToast('请先选好采购清单和配送分析表'); return; }
  if (!appState.tgtPath.toLowerCase().endsWith('.xlsx')) { showToast('目标配送分析表必须是 .xlsx 格式'); return; }
  appState.activeDupPolicy = dupPolicy;
  appState.running = true;
  document.getElementById('btnRun').disabled = true;
  document.getElementById('btnRun').textContent = '正在合并…';
  document.getElementById('progFill').style.width = '35%';
  document.getElementById('resultBanner').classList.remove('show');
  setStatus('合并中', 'busy');
  CATS.forEach(c => { appState.counts[c] = 0; appState.amounts[c] = 0; });
  renderCategories();
  appendLog('— 开始读取并归类表格…');
  if (window.pywebview) {
    window.pywebview.api.run_merge(appState.srcPath, appState.tgtPath, appState.tempManual, dupPolicy, skipUnknown);
  }
}

window.__onLog = function(line) { appendLog(line); };

window.__onDuplicates = function(info) {
  appState.running = false;
  document.getElementById('btnRun').disabled = false;
  document.getElementById('btnRun').textContent = '开始合并';
  document.getElementById('progFill').style.width = '50%';
  setStatus('检测到重复记录', 'busy');
  const dates = (info.overlap_dates || []).join('、') || '无';
  const samples = (info.sample_names || []).join('、');
  document.getElementById('dupDetail').innerHTML = `
    <div><b>源文件总记录数：</b>${info.total_src || 0} 条</div>
    <div><b>完全重复条目数：</b>${info.exact_count || 0} 条</div>
    <div><b>重叠送货日期：</b>${esc(dates)}</div>
    ${samples ? `<div><b>重复品名示例：</b>${esc(samples)}</div>` : ''}
  `;
  document.getElementById('dupMask').classList.add('show');
};

function resolveDuplicates(action) {
  document.getElementById('dupMask').classList.remove('show');
  if (action === 'cancel') {
    setStatus('已取消', 'ok');
    appendLog('— 已取消合并（检测到重复记录）。');
    return;
  }
  appendLog(action === 'skip' ? '— 用户选择：跳过重复项并继续合并…' : '— 用户选择：强制追加全部条目…');
  startMerge(action, false);
}

function updateUnknownProgress() {
  const total = appState.pendingUnknown.length;
  const picked = appState.pendingUnknown.filter(n => !!appState.tempManual[n]).length;
  document.getElementById('unkProgressPill').textContent = `已选 ${picked} / ${total}`;
}

window.__onUnknown = function(items) {
  appState.running = false;
  document.getElementById('btnRun').disabled = false;
  document.getElementById('btnRun').textContent = '开始合并';
  document.getElementById('progFill').style.width = '60%';
  setStatus('待确认新品名', 'busy');
  appState.pendingUnknown = items || [];
  document.getElementById('unkList').innerHTML = appState.pendingUnknown.map((name, idx) => {
    const cur = appState.tempManual[name] || '';
    return `<div class="unk-row" data-unk-idx="${idx}">
      <div class="unk-name">${idx + 1}. ${esc(name)}</div>
      <div class="cat-pills">
        ${CATS.map(c => `<button class="cat-pill ${cur===c?'active':''}" data-unk-idx="${idx}" data-cat="${esc(c)}">${esc(c)}</button>`).join('')}
      </div>
    </div>`;
  }).join('');
  updateUnknownProgress();
  document.getElementById('unknownMask').classList.add('show');
};

function cancelUnknown() {
  document.getElementById('unknownMask').classList.remove('show');
  setStatus('已取消', 'ok');
}

async function submitUnknown(allowSkip) {
  const remember = document.getElementById('chkRemember').checked;
  const picked = {};
  const missingIdx = [];
  appState.pendingUnknown.forEach((n, idx) => {
    if (appState.tempManual[n]) picked[n] = appState.tempManual[n];
    else missingIdx.push(idx);
  });
  if (!allowSkip && missingIdx.length > 0) {
    document.querySelectorAll('#unkList .unk-row').forEach(el => {
      el.classList.toggle('unpicked', missingIdx.includes(Number(el.dataset.unkIdx)));
    });
    showToast(`还有 ${missingIdx.length} 个新品名未选品类；如需跳过请点「暂缓未选项并合并」`);
    return;
  }
  document.getElementById('unknownMask').classList.remove('show');
  if (remember && Object.keys(picked).length && window.pywebview) {
    const res = await window.pywebview.api.batch_save_rules(picked, 'canteen');
    appState.customRules = res.custom_rules || {};
    appState.profileRules = res.profile_rules || appState.profileRules;
    renderDict();
  }
  startMerge(appState.activeDupPolicy, allowSkip);
}

window.__onMergeDone = function(res) {
  appState.running = false;
  document.getElementById('btnRun').disabled = false;
  document.getElementById('btnRun').textContent = '开始合并';
  if (!res || !res.ok) {
    document.getElementById('progFill').style.width = '0%';
    setStatus('出错', 'err');
    appendLog('✗ 出错：' + (res ? res.error : '未知错误'));
    showToast('合并失败，请查看日志');
    return;
  }
  const st = res.stats || {};
  appState.counts = st.counts || appState.counts;
  appState.amounts = st.amounts || appState.amounts;
  appState.lastOutPath = st.out_path || '';
  appState.history = res.history || appState.history;
  document.getElementById('progFill').style.width = '100%';
  setStatus('合并完成', 'ok');
  const skippedNote = st.skipped_unknown && st.skipped_unknown.length ? `，暂缓 ${st.skipped_unknown.length} 个新品名` : '';
  document.getElementById('resultText').textContent = `✓ 已生成：${res.out_name}（共 ${st.total_rows} 条${skippedNote}）`;
  document.getElementById('resultBanner').classList.add('show');
  appendLog(`✓ 完成！输出文件：${appState.lastOutPath}`);
  renderCategories();
  renderDashboard();
  showToast('食堂表格合并完成！');
};

// ==================== 通用分类 Beta 逻辑 ====================
function renderProfileSelectors() {
  const list = appState.profiles || [];
  const opts = list.map(p => `<option value="${esc(p.id)}">${esc(p.name)}${p.customized ? ' *' : ''}</option>`).join('');
  document.getElementById('genProfileSelect').innerHTML = opts;
  document.getElementById('edProfileSelect').innerHTML = opts;
  if (!getProfileById(appState.activeProfileId) && list.length) appState.activeProfileId = list[0].id;
  if (!getProfileById(appState.editorProfileId) && list.length) appState.editorProfileId = list[0].id;
  document.getElementById('genProfileSelect').value = appState.activeProfileId;
  document.getElementById('edProfileSelect').value = appState.editorProfileId;
}

async function loadGeneralFile(fullPath) {
  if (!window.pywebview) return;
  setStatus('解析表头中', 'busy');
  const res = await window.pywebview.api.inspect_general_excel(fullPath);
  if (!res || !res.ok) {
    setStatus('解析失败', 'err');
    showToast('读取失败：' + (res ? res.error : '未知错误'));
    return;
  }
  appState.genPath = fullPath;
  appState.genInfo = res.info;
  appState.genOverrides = {};
  appState.genPreview = null;
  document.getElementById('genResultBanner').classList.remove('show');
  const pathEl = document.getElementById('genPathText');
  pathEl.textContent = fullPath;
  pathEl.classList.add('has-file');
  document.getElementById('dzGenSrc').classList.add('filled');

  const sheets = res.info.sheets || [];
  document.getElementById('genSheet').innerHTML = sheets.map(s =>
    `<option value="${esc(s.name)}">${esc(s.name)}（约 ${s.data_rows} 行）</option>`
  ).join('');
  document.getElementById('genSheet').value = res.info.default_sheet;
  onGenSheetChange();
  setStatus('已载入表格', 'ok');
  showToast(`已探测工作表与字段，点击「运行预览」查看分类结果`);
  await runGeneralPreview();
}

function onGenSheetChange() {
  if (!appState.genInfo) return;
  const sname = document.getElementById('genSheet').value;
  const sh = (appState.genInfo.sheets || []).find(s => s.name === sname);
  if (!sh) return;
  document.getElementById('genHeaderRow').value = sh.header_row || 1;
  document.getElementById('genTargetCol').innerHTML = (sh.columns || []).map(c =>
    `<option value="${c.col}">${esc(c.letter)} 列 · ${esc(c.name)}</option>`
  ).join('');
  document.getElementById('genTargetCol').value = String(sh.recommended_col || 1);
}

function onGenProfileChange() {
  appState.activeProfileId = document.getElementById('genProfileSelect').value;
  appState.genOverrides = {};
  persistPrefs();
  if (appState.genPath) runGeneralPreview();
}

function openProfileEditorFromGen() {
  appState.editorProfileId = appState.activeProfileId;
  renderProfileSelectors();
  loadProfileIntoEditor(appState.editorProfileId);
  switchTab('dict');
}

async function runGeneralPreview() {
  if (!appState.genPath || !window.pywebview) {
    showToast('请先选择待分类 Excel 文件');
    return;
  }
  const sheet = document.getElementById('genSheet').value;
  const hrow = Number(document.getElementById('genHeaderRow').value) || 1;
  const tcol = Number(document.getElementById('genTargetCol').value) || 1;
  const pid = document.getElementById('genProfileSelect').value;
  setStatus('规则匹配中', 'busy');
  const res = await window.pywebview.api.preview_general(appState.genPath, sheet, hrow, tcol, pid, appState.genOverrides);
  if (!res || !res.ok) {
    setStatus('匹配出错', 'err');
    showToast('分类预览失败：' + (res ? res.error : '未知错误'));
    return;
  }
  appState.genPreview = res.result;
  setStatus('预览就绪', 'ok');
  renderGeneralPreview();
}

function setGenFilter(flt) {
  appState.genFilter = flt;
  document.querySelectorAll('[data-gfilter]').forEach(b => b.classList.toggle('active-filter', b.dataset.gfilter === flt));
  renderGeneralPreview();
}

function renderGeneralPreview() {
  const data = appState.genPreview;
  if (!data) return;
  const sum = data.summary || {};
  const prof = getProfileById(data.profile_id);
  const catNames = (prof ? prof.categories : []).map(c => c.name);
  const overrideCnt = Object.keys(appState.genOverrides || {}).length;
  const btnSaveOv = document.getElementById('btnSaveOverrides');
  btnSaveOv.style.display = overrideCnt > 0 ? '' : 'none';
  btnSaveOv.textContent = `记住 ${overrideCnt} 条修正到词典`;

  document.getElementById('genPreviewMeta').textContent =
    `场景：${data.profile_name} · 工作表：${data.sheet_name} · 总计 ${sum.total} 行 · 覆盖率 ${Math.round((sum.coverage_rate || 0) * 1000) / 10}%`;

  const chips = [
    `<span class="stat-chip">总计 ${sum.total}</span>`,
    `<span class="stat-chip ok">已分类 ${sum.matched}</span>`,
    `<span class="stat-chip err">规则冲突 ${sum.conflict}</span>`,
    `<span class="stat-chip warn">未匹配 ${sum.unmatched}</span>`,
  ];
  Object.entries(sum.counts || {}).forEach(([cname, cnt]) => {
    if (cnt > 0) chips.push(`<span class="stat-chip">${esc(cname)} ${cnt}</span>`);
  });
  document.getElementById('genStatStrip').innerHTML = chips.join('');

  const rows = (data.rows || []).filter(r => {
    if (appState.genFilter === 'all') return true;
    if (appState.genFilter === 'matched') return r.status === 'matched' || r.status === 'manual';
    return r.status === appState.genFilter;
  });

  if (!rows.length) {
    document.getElementById('genTableBody').innerHTML =
      '<tr><td colspan="5" style="text-align:center;color:var(--muted);padding:20px">当前筛选条件下暂无记录。</td></tr>';
    return;
  }

  document.getElementById('genTableBody').innerHTML = rows.slice(0, 300).map(r => {
    let hint = esc(r.matched_rule || '');
    if (r.status === 'conflict' && r.candidates && r.candidates.length) {
      hint = '⚠ ' + r.candidates.map(c => `${esc(c.category)}(${esc(c.rule)})`).join(' / ');
    } else if (r.status === 'unmatched' && r.suggestion) {
      hint = `💡 离线推荐：<b>${esc(r.suggestion.category)}</b>（像「${esc(r.suggestion.ref)}」 ${Math.round(r.suggestion.score * 100)}%）`;
    }
    const opts = ['<option value="">-- 未归类 --</option>'].concat(
      catNames.map(c => `<option value="${esc(c)}" ${r.category === c ? 'selected' : ''}>${esc(c)}</option>`)
    ).join('');
    return `<tr>
      <td>${r.row_index}</td>
      <td><b>${esc(r.raw_text || '(空)')}</b></td>
      <td><span class="st-tag ${esc(r.status)}">${esc(r.status_label)}</span></td>
      <td><select class="input gen-cat-select" data-row-idx="${r.row_index}" data-raw-text="${esc(r.raw_text)}">${opts}</select></td>
      <td><div class="gen-rule-hint">${hint}</div></td>
    </tr>`;
  }).join('');
}

async function saveGenOverridesToDict() {
  if (!appState.genPreview || !window.pywebview) return;
  const pid = appState.genPreview.profile_id;
  const mapping = {};
  (appState.genPreview.rows || []).forEach(r => {
    const key = 'row:' + r.row_index;
    if (appState.genOverrides[key] && r.raw_text) {
      mapping[r.raw_text] = appState.genOverrides[key];
    }
  });
  if (!Object.keys(mapping).length) return;
  const res = await window.pywebview.api.batch_save_rules(mapping, pid);
  appState.customRules = res.custom_rules || appState.customRules;
  appState.profileRules = res.profile_rules || appState.profileRules;
  appState.genOverrides = {};
  renderDict();
  showToast(`已将 ${Object.keys(mapping).length} 条修正永久记住到当前场景词典`);
  await runGeneralPreview();
}

async function runGeneralExport() {
  if (!appState.genPath || !window.pywebview) {
    showToast('请先选择待分类 Excel 文件');
    return;
  }
  const sheet = document.getElementById('genSheet').value;
  const hrow = Number(document.getElementById('genHeaderRow').value) || 1;
  const tcol = Number(document.getElementById('genTargetCol').value) || 1;
  const pid = document.getElementById('genProfileSelect').value;
  const splitSheets = document.getElementById('chkSplitSheets').checked;
  setStatus('正在导出结果', 'busy');
  const res = await window.pywebview.api.export_general(appState.genPath, sheet, hrow, tcol, pid, appState.genOverrides, splitSheets);
  if (!res || !res.ok) {
    setStatus('导出失败', 'err');
    showToast('导出失败：' + (res ? res.error : '未知错误'));
    return;
  }
  const exp = res.export;
  appState.genLastOutPath = exp.out_path;
  appState.generalHistory = res.general_history || appState.generalHistory;
  setStatus('导出完成', 'ok');
  const splitNote = exp.split_sheets && exp.split_sheets.length ? ` + ${exp.split_sheets.length} 个分类分表` : '';
  document.getElementById('genResultText').textContent = `✓ 已导出：${exp.out_name}（三表汇总${splitNote}）`;
  document.getElementById('genResultBanner').classList.add('show');
  renderDashboard();
  showToast('通用分类结果 Excel 已导出！');
}

function openGenResultFile() {
  if (appState.genLastOutPath && window.pywebview) window.pywebview.api.open_path(appState.genLastOutPath, false);
}
function openGenResultFolder() {
  if (appState.genLastOutPath && window.pywebview) window.pywebview.api.open_path(appState.genLastOutPath, true);
}

// ==================== 场景规则编辑器 & 场景词典 ====================
function loadProfileIntoEditor(pid) {
  const prof = getProfileById(pid);
  if (!prof) return;
  appState.editorProfileId = prof.id;
  document.getElementById('edProfileSelect').value = prof.id;
  document.getElementById('edProfileName').value = prof.name || '';
  const btnDel = document.getElementById('btnResetOrDelProf');
  if (prof.builtin) {
    btnDel.textContent = prof.customized ? '恢复默认' : '内置预设';
    btnDel.disabled = !prof.customized;
  } else {
    btnDel.textContent = '删除场景';
    btnDel.disabled = false;
  }

  document.getElementById('edCatList').innerHTML = (prof.categories || []).map((c, i) => _catCardHtml(c, i)).join('');
  renderDict();
}

function _catCardHtml(c, idx) {
  return `<div class="ed-cat-card" data-cat-card="${idx}">
    <div class="ed-cat-head">
      <input class="input ed-c-name" value="${esc(c.name || '')}" placeholder="分类名称（如：纸张耗材）" />
      <input class="input ed-c-prio" type="number" value="${Number(c.priority ?? 10)}" title="优先级（数字越小越先匹配，同数字将做冲突检测）" />
      <button class="btn btn-outline btn-sm" data-remove-cat="1">删除</button>
    </div>
    <div class="ed-cat-fields">
      <input class="input ed-c-kws" value="${esc((c.keywords || []).join('、'))}" placeholder="关键词（用顿号、逗号或空格分隔）" />
      <input class="input ed-c-exc" value="${esc((c.exclude || []).join('、'))}" placeholder="排除词（防误伤，可选）" />
    </div>
  </div>`;
}

function addEditorCategoryRow() {
  const list = document.getElementById('edCatList');
  list.insertAdjacentHTML('beforeend', _catCardHtml({ name: '', priority: 10, keywords: [], exclude: [] }, list.children.length));
  list.scrollTop = list.scrollHeight;
}

function splitTokens(str) {
  return String(str || '').split(/[,，、;\n]+/).map(s => s.trim()).filter(Boolean);
}

async function saveCurrentProfile() {
  if (!window.pywebview) return;
  const prof = getProfileById(appState.editorProfileId) || { id: appState.editorProfileId, exact_map: {}, normalize: { strip_brackets: true, lowercase: true, halfwidth: true } };
  const name = document.getElementById('edProfileName').value.trim();
  const cards = Array.from(document.querySelectorAll('#edCatList .ed-cat-card'));
  const categories = cards.map(card => ({
    name: card.querySelector('.ed-c-name').value.trim(),
    priority: Number(card.querySelector('.ed-c-prio').value) || 10,
    keywords: splitTokens(card.querySelector('.ed-c-kws').value),
    exclude: splitTokens(card.querySelector('.ed-c-exc').value),
  })).filter(c => c.name);

  if (!name || !categories.length) {
    showToast('请填写场景名称并至少保留 1 个有效分类');
    return;
  }
  const payload = {
    id: prof.id,
    name,
    description: prof.description || '',
    version: prof.version || 1,
    normalize: prof.normalize || { strip_brackets: true, lowercase: true, halfwidth: true },
    exact_map: prof.exact_map || {},
    categories,
  };
  const res = await window.pywebview.api.save_profile(payload);
  if (!res || !res.ok) {
    showToast('保存失败：' + (res ? res.error : '未知错误'));
    return;
  }
  appState.profiles = res.profiles || appState.profiles;
  appState.editorProfileId = res.profile.id;
  renderProfileSelectors();
  loadProfileIntoEditor(appState.editorProfileId);
  showToast(`场景「${name}」已保存！`);
  if (appState.genPath && appState.activeProfileId === appState.editorProfileId) {
    runGeneralPreview();
  }
}

async function createNewProfile() {
  if (!window.pywebview) return;
  const id = 'custom_' + Date.now().toString(36);
  const res = await window.pywebview.api.save_profile({
    id,
    name: '自定义分类场景',
    description: '用户新建规则驱动分类场景',
    categories: [
      { name: '类别A', priority: 10, keywords: ['示例关键词1'], exclude: [] },
      { name: '类别B', priority: 10, keywords: ['示例关键词2'], exclude: [] },
    ],
  });
  if (res && res.ok) {
    appState.profiles = res.profiles;
    appState.editorProfileId = res.profile.id;
    renderProfileSelectors();
    loadProfileIntoEditor(res.profile.id);
    showToast('已新建自定义场景，请编辑分类与关键词后保存');
  }
}

async function deleteOrResetProfile() {
  if (!window.pywebview) return;
  const res = await window.pywebview.api.delete_profile(appState.editorProfileId);
  if (res && res.ok) {
    appState.profiles = res.profiles;
    if (!getProfileById(appState.editorProfileId) && appState.profiles.length) {
      appState.editorProfileId = appState.profiles[0].id;
    }
    renderProfileSelectors();
    loadProfileIntoEditor(appState.editorProfileId);
    showToast('已完成恢复/删除');
  }
}

async function exportProfileJson() {
  if (!window.pywebview) return;
  const res = await window.pywebview.api.export_profile(appState.editorProfileId);
  if (res && res.ok) showToast('场景规则 JSON 已导出');
  else if (res && !res.cancelled) showToast('导出失败：' + (res.error || '未知错误'));
}

async function importProfileJson() {
  if (!window.pywebview) return;
  const res = await window.pywebview.api.import_profile();
  if (res && res.ok) {
    appState.profiles = res.profiles;
    appState.editorProfileId = res.profile.id;
    renderProfileSelectors();
    loadProfileIntoEditor(res.profile.id);
    showToast(`已导入场景：${res.profile.name}`);
  } else if (res && !res.cancelled) {
    showToast('导入失败：' + (res.error || '未知错误'));
  }
}

function renderDict() {
  const pid = appState.editorProfileId || 'canteen';
  const prof = getProfileById(pid);
  const cats = prof ? (prof.categories || []).map(c => c.name) : CATS;
  document.getElementById('inDictCat').innerHTML = cats.map(c => `<option value="${esc(c)}">${esc(c)}</option>`).join('');

  const dictMap = pid === 'canteen'
    ? (appState.customRules || {})
    : ((appState.profileRules || {})[pid] || {});
  const allEntries = Object.entries(dictMap);
  const qEl = document.getElementById('inDictSearch');
  const q = qEl ? qEl.value.trim().toLowerCase() : '';
  const entries = q
    ? allEntries.filter(([name, cat]) => name.toLowerCase().includes(q) || cat.toLowerCase().includes(q))
    : allEntries;

  document.getElementById('dictCountPill').textContent = q ? `${entries.length} / ${allEntries.length} 条` : `${allEntries.length} 条规则`;
  if (!entries.length) {
    document.getElementById('dictList').innerHTML = q
      ? '<div style="font-size:13px;color:var(--muted);padding:12px 4px">未找到匹配词条。</div>'
      : '<div style="font-size:13px;color:var(--muted);padding:12px 4px">当前场景暂无自定义精确词条。可在上方添加，或在分类预览中人工修正后一键记住。</div>';
    return;
  }
  document.getElementById('dictList').innerHTML = entries.map(([name, cat]) => `
    <div class="dict-item">
      <div>
        <b style="color:var(--navy)">${esc(name)}</b>
        <span class="pill" style="margin-left:8px">${esc(cat)}</span>
      </div>
      <button class="btn btn-outline btn-sm" data-del-name="${esc(name)}">删除</button>
    </div>
  `).join('');
}

async function addDictRule() {
  const pid = appState.editorProfileId || 'canteen';
  const name = document.getElementById('inDictName').value.trim();
  const cat = document.getElementById('inDictCat').value;
  if (!name) { showToast('请先输入品名'); return; }
  if (window.pywebview) {
    const res = await window.pywebview.api.set_custom_rule(name, cat, pid);
    appState.customRules = res.custom_rules || appState.customRules;
    appState.profileRules = res.profile_rules || appState.profileRules;
  }
  document.getElementById('inDictName').value = '';
  renderDict();
  showToast(`已记住：${name} → ${cat}`);
}

async function removeDictRule(name) {
  const pid = appState.editorProfileId || 'canteen';
  if (window.pywebview) {
    const res = await window.pywebview.api.delete_custom_rule(name, pid);
    appState.customRules = res.custom_rules || appState.customRules;
    appState.profileRules = res.profile_rules || appState.profileRules;
  }
  renderDict();
  showToast('已删除词条');
}

async function exportDictRules() {
  if (!window.pywebview) return;
  const res = await window.pywebview.api.export_rules(appState.editorProfileId || 'canteen');
  if (res && res.ok) showToast(`已导出 ${res.count} 条词典规则`);
  else if (res && !res.cancelled) showToast('导出失败：' + (res.error || '未知错误'));
}

async function importDictRules() {
  if (!window.pywebview) return;
  const res = await window.pywebview.api.import_rules(appState.editorProfileId || 'canteen');
  if (res && res.ok) {
    appState.customRules = res.custom_rules || appState.customRules;
    appState.profileRules = res.profile_rules || appState.profileRules;
    renderDict();
    showToast(`已导入 ${res.count} 条词典规则`);
  } else if (res && !res.cancelled) {
    showToast('导入失败：' + (res.error || '未知错误'));
  }
}

// ==================== 通用辅助与事件委托 ====================
function openResultFile() { if (appState.lastOutPath && window.pywebview) window.pywebview.api.open_path(appState.lastOutPath, false); }
function openResultFolder() { if (appState.lastOutPath && window.pywebview) window.pywebview.api.open_path(appState.lastOutPath, true); }
function openPath(p) { if (p && window.pywebview) window.pywebview.api.open_path(p, false); }
function copyLogs() { navigator.clipboard.writeText(document.getElementById('logBox').textContent).then(() => showToast('已复制运行日志')); }
function openIssues() { if (window.pywebview) { window.pywebview.api.open_issues(); showToast('正在打开 GitHub Issues…'); } }

document.getElementById('themeGrid').addEventListener('click', e => {
  const card = e.target.closest('[data-theme]');
  if (card) selectTheme(card.dataset.theme);
});
document.getElementById('histList').addEventListener('click', e => {
  const btn = e.target.closest('[data-hist-idx]');
  if (!btn) return;
  const rec = (appState.history || [])[Number(btn.dataset.histIdx)];
  if (rec && rec.out_path) openPath(rec.out_path);
});
document.getElementById('genHistList').addEventListener('click', e => {
  const btn = e.target.closest('[data-ghist-idx]');
  if (!btn) return;
  const rec = (appState.generalHistory || [])[Number(btn.dataset.ghistIdx)];
  if (rec && rec.out_path) openPath(rec.out_path);
});
document.getElementById('dictList').addEventListener('click', e => {
  const btn = e.target.closest('[data-del-name]');
  if (btn) removeDictRule(btn.dataset.delName);
});
document.getElementById('edCatList').addEventListener('click', e => {
  const btn = e.target.closest('[data-remove-cat]');
  if (btn) btn.closest('.ed-cat-card').remove();
});
document.getElementById('genTableBody').addEventListener('change', e => {
  const sel = e.target.closest('.gen-cat-select');
  if (!sel) return;
  const key = 'row:' + sel.dataset.rowIdx;
  if (sel.value) appState.genOverrides[key] = sel.value;
  else delete appState.genOverrides[key];
  runGeneralPreview();
});
document.getElementById('unkList').addEventListener('click', e => {
  const pill = e.target.closest('.cat-pill');
  if (!pill) return;
  const idx = Number(pill.dataset.unkIdx);
  const name = appState.pendingUnknown[idx];
  const cat = pill.dataset.cat;
  if (!name || !cat) return;
  appState.tempManual[name] = cat;
  const row = pill.closest('.unk-row');
  row.classList.remove('unpicked');
  row.querySelectorAll('.cat-pill').forEach(b => b.classList.toggle('active', b === pill));
  updateUnknownProgress();
});

['dzSrc', 'dzTgt', 'dzGenSrc'].forEach(id => {
  const el = document.getElementById(id);
  el.addEventListener('dragover', e => { e.preventDefault(); el.classList.add('dragover'); });
  el.addEventListener('dragleave', () => el.classList.remove('dragover'));
  el.addEventListener('drop', e => { e.preventDefault(); el.classList.remove('dragover'); });
});

window.__onDroppedFile = function(kind, fullPath) {
  if (!fullPath) return;
  if (kind === 'src') { appState.srcPath = fullPath; updateFileDisplay(); showToast('已载入采购清单'); }
  else if (kind === 'tgt') { appState.tgtPath = fullPath; updateFileDisplay(); showToast('已载入配送分析表'); }
  else if (kind === 'general') { loadGeneralFile(fullPath); }
};

window.__initFromPython = function(init) {
  if (!init) return;
  appState.theme = init.theme || 'claude';
  appState.dark = !!init.dark;
  appState.mode = init.mode || 'canteen';
  appState.activeProfileId = init.active_profile_id || 'office';
  appState.editorProfileId = appState.activeProfileId;
  appState.customRules = init.custom_rules || {};
  appState.profileRules = init.profile_rules || {};
  appState.profiles = init.profiles || [];
  appState.history = init.history || [];
  appState.generalHistory = init.general_history || [];
  applyTheme();
  renderProfileSelectors();
  loadProfileIntoEditor(appState.editorProfileId);
  renderCategories();
  renderDashboard();
  switchMode(appState.mode);
  if (init.last_error) showToast(init.last_error);
};

applyTheme();
renderCategories();
renderDashboard();
renderDict();

window.addEventListener('pywebviewready', async () => {
  try {
    const init = await window.pywebview.api.get_init_state();
    window.__initFromPython(init);
  } catch (e) {}
});
