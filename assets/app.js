// 食堂配送分析合并工具 — 前端交互控制器
const CATS = window.APP_CATS;
const CAT_COLORS = window.APP_CAT_COLORS;
const PALETTES = window.APP_PALETTES;

let appState = {
  theme: 'claude',
  dark: false,
  srcPath: '',
  tgtPath: '',
  lastOutPath: '',
  running: false,
  counts: { '蔬菜类':0, '肉类':0, '米面粮油调料类':0, '易耗品类':0, '水果酸奶酒水':0 },
  amounts: { '蔬菜类':0, '肉类':0, '米面粮油调料类':0, '易耗品类':0, '水果酸奶酒水':0 },
  customRules: {},
  history: [],
  pendingUnknown: [],
  tempManual: {}
};

function esc(s) {
  return String(s || '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}

let toastTimer = null;
function showToast(msg) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.remove('show'), 2200);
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
    return `<button class="theme-card ${appState.theme===id?'active':''}" onclick="selectTheme('${id}')">
      <div class="swatch-row">
        <span class="swatch" style="background:${p.bg}"></span>
        <span class="swatch" style="background:${p.surface}"></span>
        <span class="swatch" style="background:${p.accent}"></span>
      </div>
      <div class="theme-name">${t.name}</div>
      <div class="theme-tag">${t.tag}</div>
    </button>`;
  }).join('');
}

function selectTheme(id) {
  appState.theme = id;
  applyTheme();
  if (window.pywebview) window.pywebview.api.save_ui_pref(appState.theme, appState.dark);
}

function toggleDark() {
  appState.dark = !appState.dark;
  applyTheme();
  if (window.pywebview) window.pywebview.api.save_ui_pref(appState.theme, appState.dark);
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
        <div class="cat-name"><span class="cat-dot" style="background:${CAT_COLORS[i]}"></span>${cat}</div>
        <div class="cat-num">${cnt} 条${amt > 0 ? `<span class="cat-amt">¥${amt.toLocaleString('zh-CN',{minimumFractionDigits:2,maximumFractionDigits:2})}</span>` : ''}</div>
      </div>
      <div class="cat-bar"><div class="cat-bar-fill" style="width:${pct}%;background:${CAT_COLORS[i]}"></div></div>
    </div>`;
  }).join('');
}

function renderDashboard() {
  const hist = appState.history || [];
  const totalRuns = hist.length;
  const totalRows = hist.reduce((s, h) => s + (h.total_rows || 0), 0);
  const totalAmt = hist.reduce((s, h) => s + (h.total_amount || 0), 0);
  document.getElementById('kpiRuns').textContent = totalRuns;
  document.getElementById('kpiRows').textContent = totalRows;
  document.getElementById('kpiAmt').textContent = '¥' + Math.round(totalAmt).toLocaleString('zh-CN');
  document.getElementById('histCountPill').textContent = totalRuns + ' 条记录';

  const latest = hist[0];
  const counts = latest ? (latest.counts || {}) : appState.counts;
  document.getElementById('dashLastMeta').textContent = latest
    ? `${latest.time} · 共 ${latest.total_rows} 条 · 预估 ¥${Number(latest.total_amount || 0).toLocaleString('zh-CN',{minimumFractionDigits:2,maximumFractionDigits:2})}`
    : '完成首次合并后自动生成统计图表';

  const maxV = Math.max(5, ...CATS.map(c => counts[c] || 0));
  document.getElementById('dashChart').innerHTML = CATS.map((cat, i) => {
    const v = counts[cat] || 0;
    const h = v > 0 ? Math.max(8, Math.round((v / maxV) * 100)) : 4;
    const shortLbl = cat.replace('米面粮油调料类','米面调料').replace('水果酸奶酒水','水果酒水');
    return `<div class="bar-col">
      <div class="bar-val">${v > 0 ? v : ''}</div>
      <div class="bar-track"><div class="bar-fill" style="height:${h}%;background:${CAT_COLORS[i]};opacity:${v>0?1:0.22}"></div></div>
      <div class="bar-lbl">${shortLbl}</div>
    </div>`;
  }).join('');

  if (!hist.length) {
    document.getElementById('histList').innerHTML = '<div style="font-size:13px;color:var(--muted);padding:12px 0">暂无合并历史记录。</div>';
  } else {
    document.getElementById('histList').innerHTML = hist.map(h => `
      <div class="hist-row">
        <div style="min-width:0">
          <div class="hist-title">${esc(h.out_name || h.tgt_name)}</div>
          <div class="hist-meta">${esc(h.time)} · 追加 ${h.total_rows} 条 · 预估 ¥${Number(h.total_amount||0).toFixed(2)}</div>
        </div>
        <button class="btn btn-soft btn-sm" onclick="openPath('${esc(h.out_path).replace(/\\/g,'\\\\')}')">打开</button>
      </div>
    `).join('');
  }
}

function renderDict() {
  const entries = Object.entries(appState.customRules || {});
  document.getElementById('dictCountPill').textContent = entries.length + ' 条规则';
  if (!entries.length) {
    document.getElementById('dictList').innerHTML = '<div style="font-size:13px;color:var(--muted);padding:14px 4px">暂无自定义规则。合并遇到新品名时勾选「记住分类」会自动收录到这里，也可在上方手动添加。</div>';
    return;
  }
  document.getElementById('dictList').innerHTML = entries.map(([name, cat]) => `
    <div class="dict-item">
      <div>
        <b style="color:var(--navy)">${esc(name)}</b>
        <span class="pill" style="margin-left:8px">${esc(cat)}</span>
      </div>
      <button class="btn btn-outline btn-sm" onclick="removeDictRule('${esc(name).replace(/'/g,"\\'")}')">删除</button>
    </div>
  `).join('');
}

async function addDictRule() {
  const name = document.getElementById('inDictName').value.trim();
  const cat = document.getElementById('inDictCat').value;
  if (!name) { showToast('请先输入品名'); return; }
  if (window.pywebview) {
    const res = await window.pywebview.api.set_custom_rule(name, cat);
    appState.customRules = res.custom_rules || {};
  } else {
    appState.customRules[name] = cat;
  }
  document.getElementById('inDictName').value = '';
  renderDict();
  showToast(`已记住：${name} → ${cat}`);
}

async function removeDictRule(name) {
  if (window.pywebview) {
    const res = await window.pywebview.api.delete_custom_rule(name);
    appState.customRules = res.custom_rules || {};
  } else {
    delete appState.customRules[name];
  }
  renderDict();
  showToast('已删除规则');
}

function updateFileDisplay() {
  const srcEl = document.getElementById('srcPathText');
  const tgtEl = document.getElementById('tgtPathText');
  const dzSrc = document.getElementById('dzSrc');
  const dzTgt = document.getElementById('dzTgt');
  if (appState.srcPath) {
    srcEl.textContent = appState.srcPath;
    srcEl.classList.add('has-file');
    dzSrc.classList.add('filled');
  } else {
    srcEl.textContent = '支持 .xls / .xlsx，按日期分工作表';
    srcEl.classList.remove('has-file');
    dzSrc.classList.remove('filled');
  }
  if (appState.tgtPath) {
    tgtEl.textContent = appState.tgtPath;
    tgtEl.classList.add('has-file');
    dzTgt.classList.add('filled');
  } else {
    tgtEl.textContent = '需为 .xlsx，含五大品类工作表';
    tgtEl.classList.remove('has-file');
    dzTgt.classList.remove('filled');
  }
}

async function pickFile(kind) {
  if (!window.pywebview) return;
  const p = await window.pywebview.api.pick_file(kind);
  if (p) {
    if (kind === 'src') appState.srcPath = p;
    else appState.tgtPath = p;
    updateFileDisplay();
  }
}

function clearAll() {
  if (appState.running) return;
  appState.srcPath = '';
  appState.tgtPath = '';
  appState.lastOutPath = '';
  appState.tempManual = {};
  CATS.forEach(c => { appState.counts[c] = 0; appState.amounts[c] = 0; });
  document.getElementById('progFill').style.width = '0%';
  document.getElementById('resultBanner').classList.remove('show');
  document.getElementById('logBox').textContent = '已清空。请重新选择文件后点击「开始合并」。';
  setStatus('就绪', 'ok');
  updateFileDisplay();
  renderCategories();
}

async function startMerge() {
  if (appState.running) return;
  if (!appState.srcPath || !appState.tgtPath) {
    showToast('请先选好采购清单和配送分析表');
    return;
  }
  if (!appState.tgtPath.toLowerCase().endsWith('.xlsx')) {
    showToast('目标配送分析表必须是 .xlsx 格式');
    return;
  }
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
    window.pywebview.api.run_merge(appState.srcPath, appState.tgtPath, appState.tempManual);
  }
}

window.__onLog = function(line) { appendLog(line); };

window.__onUnknown = function(items) {
  appState.running = false;
  document.getElementById('btnRun').disabled = false;
  document.getElementById('btnRun').textContent = '开始合并';
  document.getElementById('progFill').style.width = '60%';
  setStatus('待确认新品名', 'busy');
  appState.pendingUnknown = items || [];
  const box = document.getElementById('unkList');
  box.innerHTML = appState.pendingUnknown.map((name, idx) => `
    <div class="unk-row">
      <div class="unk-name">${idx + 1}. ${esc(name)}</div>
      <div class="cat-pills" data-name="${esc(name)}">
        ${CATS.map(c => `<button class="cat-pill" onclick="pickUnkCat(this, '${esc(name).replace(/'/g,"\\'")}', '${c}')">${c}</button>`).join('')}
      </div>
    </div>
  `).join('');
  document.getElementById('unknownMask').classList.add('show');
};

function pickUnkCat(btn, name, cat) {
  appState.tempManual[name] = cat;
  btn.parentElement.querySelectorAll('.cat-pill').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
}

function cancelUnknown() {
  document.getElementById('unknownMask').classList.remove('show');
  setStatus('已取消', 'ok');
}

async function submitUnknown() {
  const remember = document.getElementById('chkRemember').checked;
  const picked = {};
  appState.pendingUnknown.forEach(n => {
    if (appState.tempManual[n]) picked[n] = appState.tempManual[n];
  });
  document.getElementById('unknownMask').classList.remove('show');
  if (remember && Object.keys(picked).length && window.pywebview) {
    const res = await window.pywebview.api.batch_save_rules(picked);
    appState.customRules = res.custom_rules || {};
    renderDict();
  }
  appendLog(`已指定 ${Object.keys(picked).length} 个新品名分类，继续合并…`);
  startMerge();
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
  document.getElementById('resultText').textContent = `✓ 已生成：${res.out_name}（共 ${st.total_rows} 条）`;
  document.getElementById('resultBanner').classList.add('show');
  appendLog(`✓ 完成！输出文件：${appState.lastOutPath}`);
  renderCategories();
  renderDashboard();
  showToast('表格合并完成！');
};

function openResultFile() {
  if (appState.lastOutPath && window.pywebview) window.pywebview.api.open_path(appState.lastOutPath, false);
}
function openResultFolder() {
  if (appState.lastOutPath && window.pywebview) window.pywebview.api.open_path(appState.lastOutPath, true);
}
function openPath(p) {
  if (p && window.pywebview) window.pywebview.api.open_path(p, false);
}
function copyLogs() {
  navigator.clipboard.writeText(document.getElementById('logBox').textContent).then(() => showToast('已复制运行日志'));
}
function openIssues() {
  if (window.pywebview) {
    window.pywebview.api.open_issues();
    showToast('正在打开 GitHub Issues…');
  }
}

['dzSrc', 'dzTgt'].forEach(id => {
  const el = document.getElementById(id);
  el.addEventListener('dragover', e => { e.preventDefault(); el.classList.add('dragover'); });
  el.addEventListener('dragleave', () => el.classList.remove('dragover'));
  el.addEventListener('drop', e => { e.preventDefault(); el.classList.remove('dragover'); });
});

window.__onDroppedFile = function(kind, fullPath) {
  if (!fullPath) return;
  if (kind === 'src') appState.srcPath = fullPath;
  else appState.tgtPath = fullPath;
  updateFileDisplay();
  showToast('已载入文件');
};

window.__initFromPython = function(init) {
  if (!init) return;
  appState.theme = init.theme || 'claude';
  appState.dark = !!init.dark;
  appState.customRules = init.custom_rules || {};
  appState.history = init.history || [];
  applyTheme();
  renderCategories();
  renderDashboard();
  renderDict();
};

document.getElementById('inDictCat').innerHTML = CATS.map(c => `<option value="${c}">${c}</option>`).join('');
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
