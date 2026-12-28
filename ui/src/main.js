import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';

const app = new App({ name: 'Excel Studio', version: '1.0.0' }, {});

const state = {
  engine: 'auto',
  workbook: '',
  sheet: '',
  data: null,
  lastPreview: null,
  anchor: null,       // { r, c }
  selectedKeys: new Set(), // "r,c"
  isDragging: false,
  dragBaseKeys: new Set(),
  maxRows: 300,
  maxCols: 60,
  revisionMarks: new Map(), // "r,c" -> { note, strikethrough }
};

function colIndexFromLetters(letters) {
  let n = 0;
  for (const ch of String(letters || '').toUpperCase()) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n - 1;
}

function setRevisionMarks(marksList) {
  state.revisionMarks = new Map();
  if (!Array.isArray(marksList)) return;
  for (const m of marksList) {
    const raw = String(m?.cell || '').replace(/\$/g, '').trim();
    if (!raw) continue;
    const parts = raw.split(':');
    const parseAddr = (addr) => {
      const match = addr.match(/^([A-Z]+)(\d+)$/i);
      if (!match) return null;
      return { c: colIndexFromLetters(match[1]), r: Number(match[2]) - 1 };
    };
    const p1 = parseAddr(parts[0]);
    const p2 = parts[1] ? parseAddr(parts[1]) : p1;
    if (!p1 || !p2) continue;
    for (let r = Math.min(p1.r, p2.r); r <= Math.max(p1.r, p2.r); r++) {
      for (let c = Math.min(p1.c, p2.c); c <= Math.max(p1.c, p2.c); c++) {
        state.revisionMarks.set(cellKey(r, c), {
          note: m.note || '',
          strikethrough: Boolean(m.strikethrough),
        });
      }
    }
  }
}

const el = (id) => document.getElementById(id);

function colLetter(idx) {
  let s = '';
  let n = idx + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function showError(msg) {
  const box = el('error-box');
  if (!msg) {
    box.textContent = '';
    box.classList.add('hidden');
  } else {
    box.textContent = msg;
    box.classList.remove('hidden');
  }
}

function renderBadges(status) {
  const ex = status?.excel;
  const wps = status?.wps;

  const exBadge = el('badge-excel');
  exBadge.className = 'badge' + (ex?.connected ? ' on-excel' : '');
  exBadge.innerHTML = `<span class="dot"></span>MS Excel: ${
    ex?.connected ? `Đã kết nối (${ex.workbooks?.length || 0} file)` : 'Chưa mở'
  }`;

  const wpsBadge = el('badge-wps');
  wpsBadge.className = 'badge' + (wps?.connected ? ' on-wps' : '');
  wpsBadge.innerHTML = `<span class="dot"></span>WPS: ${
    wps?.connected ? `Đã kết nối (${wps.workbooks?.length || 0} file)` : 'Chưa mở'
  }`;
}

function renderWorkbooks(status) {
  const sel = el('workbook-select');
  const activeEng = status?.active_engine;
  const engObj = activeEng ? status?.[activeEng] : null;
  const wbs = engObj?.workbooks || [];

  sel.innerHTML = '';
  if (!wbs.length) {
    const opt = document.createElement('option');
    opt.value = '';
    opt.textContent = '(Chưa có workbook nào đang mở)';
    sel.appendChild(opt);
    state.workbook = '';
    return;
  }

  for (const wb of wbs) {
    const opt = document.createElement('option');
    opt.value = wb.name;
    opt.textContent = `${wb.name} [${activeEng.toUpperCase()}]`;
    sel.appendChild(opt);
  }

  if (state.workbook && wbs.some((w) => w.name === state.workbook)) {
    sel.value = state.workbook;
  } else {
    state.workbook = engObj?.active_workbook || wbs[0].name;
    sel.value = state.workbook;
  }
}

function renderSheets(status, preview) {
  const tabs = el('sheet-tabs');
  tabs.innerHTML = '';
  const activeEng = status?.active_engine;
  const wbs = activeEng ? status?.[activeEng]?.workbooks || [] : [];
  const wb = wbs.find((w) => w.name === state.workbook) || wbs[0];
  if (!wb || !wb.sheets?.length) return;

  const currentSheet = preview?.sheet || state.sheet || wb.sheets[0];
  state.sheet = currentSheet;

  for (const name of wb.sheets) {
    const btn = document.createElement('button');
    btn.className = 'tab' + (name === currentSheet ? ' active' : '');
    btn.textContent = name;
    btn.onclick = () => {
      state.sheet = name;
      refreshState();
    };
    tabs.appendChild(btn);
  }
}

function cellKey(r, c) {
  return `${r},${c}`;
}

function parseCellKey(k) {
  const [r, c] = k.split(',').map(Number);
  return { r, c };
}

function addRectToSet(set, r1, c1, r2, c2) {
  const rMin = Math.min(r1, r2);
  const rMax = Math.max(r1, r2);
  const cMin = Math.min(c1, c2);
  const cMax = Math.max(c1, c2);
  for (let r = rMin; r <= rMax; r++) {
    for (let c = cMin; c <= cMax; c++) {
      set.add(cellKey(r, c));
    }
  }
}

function formatSelectionAddress(keys) {
  if (!keys.size) return '';
  const coords = Array.from(keys).map(parseCellKey);
  if (coords.length === 1) {
    return `${colLetter(coords[0].c)}${coords[0].r + 1}`;
  }
  let rMin = Infinity, rMax = -Infinity, cMin = Infinity, cMax = -Infinity;
  for (const { r, c } of coords) {
    if (r < rMin) rMin = r;
    if (r > rMax) rMax = r;
    if (c < cMin) cMin = c;
    if (c > cMax) cMax = c;
  }
  const rectArea = (rMax - rMin + 1) * (cMax - cMin + 1);
  if (rectArea === coords.length) {
    return `${colLetter(cMin)}${rMin + 1}:${colLetter(cMax)}${rMax + 1}`;
  }
  const previewAddrs = coords.slice(0, 4).map(({ r, c }) => `${colLetter(c)}${r + 1}`);
  return coords.length > 4 ? `${previewAddrs.join(', ')} (+${coords.length - 4} ô)` : previewAddrs.join(', ');
}

function syncSelectionUI(preview) {
  const container = el('grid-container');
  const cells = container.querySelectorAll('td.cell');
  for (const td of cells) {
    const r = Number(td.dataset.r);
    const c = Number(td.dataset.c);
    const k = cellKey(r, c);
    td.classList.toggle('selected', state.selectedKeys.has(k));
    td.classList.toggle('anchor', state.anchor && state.anchor.r === r && state.anchor.c === c);
  }
  const addrSummary = formatSelectionAddress(state.selectedKeys);
  if (addrSummary) {
    el('cell-addr').value = addrSummary;
  }
  if (state.selectedKeys.size === 1 && preview) {
    const { r, c } = parseCellKey(Array.from(state.selectedKeys)[0]);
    const formulas = preview.formulas || preview.values;
    const fml = formulas?.[r]?.[c];
    el('cell-val').value = fml === null || fml === undefined ? '' : String(fml);
  }
}

function renderGrid(preview) {
  const container = el('grid-container');
  const statusLine = el('status-line');

  if (!preview || !preview.values?.length) {
    statusLine.textContent = '';
    container.className = 'empty';
    container.textContent =
      'Mở một file trong Microsoft Excel hoặc WPS Spreadsheets (hoặc bấm "Tạo mới" / "Mở file") để xem dữ liệu trực tiếp.';
    return;
  }

  state.lastPreview = preview;
  state.selectedKeys = new Set();
  state.anchor = null;
  const totR = preview.total_rows ? `/${preview.total_rows}` : '';
  const totC = preview.total_cols ? `/${preview.total_cols}` : '';
  const location = document.createElement('span');
  location.textContent = `Engine: ${String(preview.engine || '').toUpperCase()} | Workbook: ${preview.workbook} | Sheet: ${preview.sheet}`;
  const dimensions = document.createElement('span');
  dimensions.textContent = `Vùng: ${preview.address} (${preview.rows}${totR}×${preview.cols}${totC})`;
  statusLine.replaceChildren(location, dimensions);

  const values = preview.values;
  const formulas = preview.formulas || values;
  const cols = preview.cols || values[0].length;

  const table = document.createElement('table');
  const thead = document.createElement('thead');
  const headRow = document.createElement('tr');
  const corner = document.createElement('th');
  corner.textContent = '#';
  headRow.appendChild(corner);

  for (let c = 0; c < cols; c++) {
    const th = document.createElement('th');
    th.textContent = colLetter(c);
    headRow.appendChild(th);
  }
  thead.appendChild(headRow);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  for (let r = 0; r < values.length; r++) {
    const tr = document.createElement('tr');
    const rowNum = document.createElement('td');
    rowNum.className = 'row-num';
    rowNum.textContent = String(r + 1);
    tr.appendChild(rowNum);

    for (let c = 0; c < cols; c++) {
      const td = document.createElement('td');
      td.className = 'cell';
      td.dataset.r = String(r);
      td.dataset.c = String(c);
      const val = values[r]?.[c];
      const fml = formulas[r]?.[c];
      td.textContent = val === null || val === undefined ? '' : String(val);
      const origBg = preview.bg_colors?.[r]?.[c];
      const origFg = preview.font_colors?.[r]?.[c];
      const origBold = preview.bold_flags?.[r]?.[c];
      const origItalic = preview.italic_flags?.[r]?.[c];
      if (origBg) td.style.backgroundColor = origBg;
      if (origFg) td.style.color = origFg;
      if (origBold) td.style.fontWeight = '700';
      if (origItalic) td.style.fontStyle = 'italic';
      const revMark = state.revisionMarks.get(cellKey(r, c));
      if (revMark) {
        td.classList.add('rev-changed');
        if (origBg) td.classList.add('has-orig-bg');
        if (revMark.strikethrough) td.classList.add('rev-deleted');
        const parts = [];
        if (revMark.note) parts.push(revMark.note);
        if (typeof fml === 'string' && fml.startsWith('=')) parts.push(`Công thức: ${fml}`);
        td.title = parts.join('\n');
      } else if (typeof fml === 'string' && fml.startsWith('=')) {
        td.title = `${colLetter(c)}${r + 1}: ${fml}`;
      }

      td.onmousedown = (e) => {
        if (e.button !== 0) return;
        e.preventDefault();
        const k = cellKey(r, c);
        const isCtrl = e.ctrlKey || e.metaKey;
        const isShift = e.shiftKey;

        if (isShift && state.anchor) {
          const next = isCtrl ? new Set(state.selectedKeys) : new Set();
          addRectToSet(next, state.anchor.r, state.anchor.c, r, c);
          state.selectedKeys = next;
        } else if (isCtrl) {
          const next = new Set(state.selectedKeys);
          if (next.has(k)) {
            next.delete(k);
          } else {
            next.add(k);
          }
          state.selectedKeys = next;
          state.anchor = { r, c };
          state.isDragging = true;
          state.dragBaseKeys = new Set(next);
        } else {
          state.anchor = { r, c };
          state.selectedKeys = new Set([k]);
          state.isDragging = true;
          state.dragBaseKeys = new Set();
        }
        syncSelectionUI(preview);
      };

      td.onmouseenter = () => {
        if (!state.isDragging || !state.anchor) return;
        const next = new Set(state.dragBaseKeys);
        addRectToSet(next, state.anchor.r, state.anchor.c, r, c);
        state.selectedKeys = next;
        syncSelectionUI(preview);
      };

      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
  table.appendChild(tbody);

  container.className = '';
  container.innerHTML = '';
  container.appendChild(table);
}

window.addEventListener('mouseup', () => {
  state.isDragging = false;
});

function renderTemplateBadge(tpl) {
  const box = el('tpl-status');
  const clearBtn = el('btn-clear-tpl');
  const cloneBtn = el('btn-clone-tpl');
  if (tpl && tpl.name) {
    box.textContent = `Đang dùng mẫu: ${tpl.name} (Sheet: ${tpl.sheet} | ${tpl.rows}×${tpl.cols})`;
    box.classList.remove('hidden');
    clearBtn.classList.remove('hidden');
    cloneBtn.classList.remove('hidden');
  } else {
    box.textContent = '';
    box.classList.add('hidden');
    clearBtn.classList.add('hidden');
    cloneBtn.classList.add('hidden');
  }
}

function renderAll(payload) {
  if (!payload) return;
  state.data = payload;
  showError(payload.preview_error || payload.error || '');
  if (payload.ai_summary) {
    el('ai-hint').textContent = `✓ ${payload.ai_summary}`;
  }
  if (payload.has_api_key) {
    el('btn-toggle-key').textContent = 'API Key ✓';
  }
  if (payload.template !== undefined) {
    renderTemplateBadge(payload.template);
  }
  renderBadges(payload.status);
  renderWorkbooks(payload.status);
  renderSheets(payload.status, payload.preview);
  renderGrid(payload.preview);
}

function parseToolResult(res) {
  if (!res || typeof res !== 'object') return null;
  if (res.structuredContent !== undefined) return res.structuredContent;
  const txt = res.content?.find((c) => c.type === 'text')?.text;
  if (!txt) return null;
  try {
    return JSON.parse(txt);
  } catch {
    return null;
  }
}

async function refreshState() {
  try {
    showError('');
    const res = await app.callServerTool({
      name: 'app_refresh_state',
      arguments: {
        engine: state.engine,
        workbook_name: state.workbook || undefined,
        sheet: state.sheet || undefined,
        max_rows: state.maxRows,
        max_cols: state.maxCols,
      },
    });
    if (res?.isError) {
      const msg = res.content?.[0]?.text || 'app_refresh_state failed';
      showError(`Lỗi server: ${msg}`);
      return;
    }
    const payload = parseToolResult(res);
    if (payload) {
      renderAll(payload);
    } else {
      showError('Không nhận được dữ liệu structuredContent từ Excel Studio.');
    }
  } catch (err) {
    showError(`Lỗi làm mới: ${err?.message || err}`);
  }
}

el('engine-select').onchange = (e) => {
  state.engine = e.target.value;
  state.workbook = '';
  state.sheet = '';
  refreshState();
};

el('limit-select').onchange = (e) => {
  state.maxRows = Number(e.target.value);
  state.maxCols = state.maxRows === 0 ? 0 : 60;
  refreshState();
};

el('btn-load-full').onclick = () => {
  el('limit-select').value = '0';
  state.maxRows = 0;
  state.maxCols = 0;
  refreshState();
};

el('workbook-select').onchange = (e) => {
  state.workbook = e.target.value;
  state.sheet = '';
  refreshState();
};

el('btn-refresh').onclick = () => refreshState();

el('btn-dup-sheet').onclick = async () => {
  try {
    showError('');
    const res = await app.callServerTool({
      name: 'app_duplicate_sheet',
      arguments: {
        sheet: state.sheet || undefined,
        workbook_name: state.workbook || undefined,
        engine: state.engine,
      },
    });
    const payload = parseToolResult(res);
    if (payload?.error) return showError(payload.error);
    if (payload) {
      state.sheet = '';
      renderAll(payload);
    }
  } catch (err) {
    showError(`Lỗi nhân bản sheet: ${err?.message || err}`);
  }
};

el('btn-sync-excel').onclick = async () => {
  const preview = state.lastPreview;
  if (!preview || !preview.values?.length) {
    return showError('Chưa có dữ liệu trên giao diện để đồng bộ sang Excel/WPS.');
  }
  const btn = el('btn-sync-excel');
  btn.disabled = true;
  try {
    showError('');
    el('ai-hint').textContent = 'Đang ép đồng bộ dữ liệu sang Excel/WPS...';
    const startCell = String(preview.address || 'A1').split(':')[0].replace(/\$/g, '').trim() || 'A1';
    const res = await app.callServerTool({
      name: 'app_sync_grid_to_excel',
      arguments: {
        values: preview.values,
        formulas: preview.formulas || undefined,
        start_cell: startCell,
        sheet: preview.sheet || state.sheet || undefined,
        workbook_name: preview.workbook || state.workbook || undefined,
        engine: state.engine,
      },
    });
    const payload = parseToolResult(res);
    if (payload?.error) {
      showError(payload.error);
      return;
    }
    if (payload) {
      renderAll(payload);
    }
  } catch (err) {
    showError(`Lỗi đồng bộ sang Excel: ${err?.message || err}`);
  } finally {
    btn.disabled = false;
  }
};

el('btn-new').onclick = async () => {
  try {
    showError('');
    await app.callServerTool({
      name: 'excel_new_workbook',
      arguments: { engine: state.engine },
    });
    state.workbook = '';
    state.sheet = '';
    await refreshState();
  } catch (err) {
    showError(`Không tạo được workbook: ${err?.message || err}`);
  }
};

el('btn-open').onclick = async () => {
  const path = el('open-path').value.trim();
  if (!path) {
    try {
      showError('');
      const res = await app.callServerTool({
        name: 'app_pick_and_load_file',
        arguments: { mode: 'open', engine: state.engine },
      });
      const payload = parseToolResult(res);
      if (payload?.error) return showError(payload.error);
      if (payload?.cancelled) return;
      if (payload?.picked_path) el('open-path').value = payload.picked_path;
      if (payload?.status) {
        state.workbook = '';
        state.sheet = '';
        renderAll(payload);
      }
    } catch (err) {
      showError(`Không mở được file: ${err?.message || err}`);
    }
    return;
  }
  try {
    showError('');
    await app.callServerTool({
      name: 'excel_open_file',
      arguments: { path, engine: state.engine },
    });
    state.workbook = '';
    state.sheet = '';
    await refreshState();
  } catch (err) {
    showError(`Không mở được file: ${err?.message || err}`);
  }
};

el('btn-save').onclick = async () => {
  try {
    showError('');
    await app.callServerTool({
      name: 'excel_save_workbook',
      arguments: {
        workbook_name: state.workbook || undefined,
        engine: state.engine,
      },
    });
    await refreshState();
  } catch (err) {
    showError(`Lỗi lưu file: ${err?.message || err}`);
  }
};

el('btn-selection').onclick = async () => {
  try {
    showError('');
    const res = await app.callServerTool({
      name: 'app_read_selection',
      arguments: { engine: state.engine },
    });
    const payload = res.structuredContent;
    if (payload?.error) {
      showError(payload.error);
    } else if (payload?.selection) {
      renderGrid(payload.selection);
    }
  } catch (err) {
    showError(`Không đọc được vùng chọn: ${err?.message || err}`);
  }
};

el('btn-write').onclick = async () => {
  const cell = el('cell-addr').value.trim();
  const raw = el('cell-val').value;
  if (!cell) return showError('Vui lòng nhập địa chỉ ô (vd: A1).');
  const num = Number(raw);
  const value = raw !== '' && !raw.startsWith('=') && !Number.isNaN(num) ? num : raw;
  try {
    showError('');
    await app.callServerTool({
      name: 'excel_write_cell',
      arguments: {
        cell,
        value,
        sheet: state.sheet || undefined,
        workbook_name: state.workbook || undefined,
        engine: state.engine,
      },
    });
    await refreshState();
  } catch (err) {
    showError(`Không ghi được ô ${cell}: ${err?.message || err}`);
  }
};

function buildSelectedPayload() {
  const preview = state.lastPreview;
  if (!preview) return null;
  if (state.selectedKeys.size > 0) {
    const coords = Array.from(state.selectedKeys).map(parseCellKey).sort((a, b) => (a.r - b.r) || (a.c - b.c));
    const selectedCells = coords.map(({ r, c }) => ({
      cell: `${colLetter(c)}${r + 1}`,
      value: preview.values?.[r]?.[c] ?? null,
      formula: preview.formulas?.[r]?.[c] ?? null,
    }));
    const labelAddr = formatSelectionAddress(state.selectedKeys);
    return {
      labelAddr,
      data: {
        engine: preview.engine,
        workbook: preview.workbook,
        sheet: preview.sheet,
        selected_address: labelAddr,
        selected_count: selectedCells.length,
        cells: selectedCells,
      },
    };
  }
  return {
    labelAddr: preview.address,
    data: preview,
  };
}

el('btn-send-ai').onclick = async () => {
  const built = buildSelectedPayload();
  if (!built) return showError('Chưa có dữ liệu bảng tính để gửi cho AI.');
  const preview = state.lastPreview;
  try {
    await app.updateModelContext({
      content: [
        {
          type: 'text',
          text: JSON.stringify(built.data, null, 2),
          _meta: {
            'com.google.antigravity/ui': {
              label: `${preview.workbook} (${preview.sheet}!${built.labelAddr})`,
            },
          },
        },
      ],
    });
  } catch (err) {
    showError(`Không gửi được ngữ cảnh: ${err?.message || err}`);
  }
};

async function sendAiRequest() {
  const input = el('ai-prompt');
  const promptText = input.value.trim();
  if (!promptText) return showError('Vui lòng nhập yêu cầu cần AI thực hiện.');

  const caps = app.getHostCapabilities();
  const built = buildSelectedPayload();
  const hasKey = Boolean(state.data?.has_api_key);
  const btn = el('btn-ask-ai');
  btn.disabled = true;

  try {
    showError('');
    // Nếu đang ở Side Pane (có caps.message) và chưa cài API Key riêng -> gửi thẳng vào cuộc trò chuyện hiện tại
    if (caps?.message && !hasKey) {
      let fullMessage = promptText;
      if (built) {
        const preview = state.lastPreview;
        fullMessage =
          `[Excel Studio - ${String(preview.engine || '').toUpperCase()}] ` +
          `Workbook: "${preview.workbook}", Sheet: "${preview.sheet}", Vùng đang chọn: ${built.labelAddr}\n` +
          `Yêu cầu: ${promptText}\n\n` +
          `Dữ liệu vùng liên quan:\n\`\`\`json\n${JSON.stringify(built.data, null, 2)}\n\`\`\``;
      }
      await app.sendMessage({
        role: 'user',
        content: [{ type: 'text', text: fullMessage }],
      });
      input.value = '';
      el('ai-hint').textContent = '✓ Đã gửi yêu cầu cho AI trong cuộc trò chuyện hiện tại.';
      return;
    }

    // Chạy trực tiếp qua backend MCP (dùng Gemini API Key nếu có, hoặc Smart Local Parser)
    el('ai-hint').textContent = 'Đang xử lý yêu cầu trên Excel/WPS...';
    const rangeRef = formatSelectionAddress(state.selectedKeys) || el('cell-addr').value.trim() || 'A1';
    const res = await app.callServerTool({
      name: 'app_ai_execute',
      arguments: {
        prompt: promptText,
        context_json: built ? JSON.stringify(built.data) : '{}',
        range_ref: rangeRef.includes('+') || rangeRef.includes(',') ? 'A1' : rangeRef,
        sheet: state.sheet || undefined,
        workbook_name: state.workbook || undefined,
        engine: state.engine,
      },
    });
    const payload = parseToolResult(res);
    if (payload?.need_api_key) {
      el('key-row').classList.remove('hidden');
      showError(payload.error);
      el('ai-hint').textContent = 'Nhập Gemini API Key ở trên (1 lần duy nhất) để AI sửa trực tiếp ngay tại đây.';
      return;
    }
    if (payload?.error) {
      showError(payload.error);
      return;
    }
    if (payload) {
      renderAll(payload);
      input.value = '';
    }
  } catch (err) {
    showError(`Không thực hiện được yêu cầu: ${err?.message || err}`);
  } finally {
    btn.disabled = false;
  }
}

el('btn-toggle-key').onclick = () => {
  el('key-row').classList.toggle('hidden');
};

el('btn-save-key').onclick = async () => {
  const key = el('api-key-input').value.trim();
  if (!key) return showError('Vui lòng dán Gemini API Key.');
  try {
    showError('');
    const res = await app.callServerTool({
      name: 'app_set_api_key',
      arguments: { api_key: key },
    });
    const payload = parseToolResult(res);
    if (payload?.has_api_key) {
      if (state.data) state.data.has_api_key = true;
      el('btn-toggle-key').textContent = 'API Key ✓';
      el('key-row').classList.add('hidden');
      el('ai-hint').textContent = '✓ Đã lưu Gemini API Key! Bây giờ bạn có thể gõ mọi yêu cầu AI ngay tại đây.';
    }
  } catch (err) {
    showError(`Lỗi lưu API Key: ${err?.message || err}`);
  }
};

el('btn-ask-ai').onclick = () => sendAiRequest();
el('ai-prompt').onkeydown = (e) => {
  if (e.key === 'Enter' && (e.ctrlKey || !e.shiftKey)) {
    e.preventDefault();
    sendAiRequest();
  }
};

async function runQuickAction(action) {
  try {
    showError('');
    const rangeRef = formatSelectionAddress(state.selectedKeys) || el('cell-addr').value.trim() || 'A1';
    const res = await app.callServerTool({
      name: 'app_quick_action',
      arguments: {
        action,
        range_ref: rangeRef.includes('+') || rangeRef.includes(',') ? 'A1' : rangeRef,
        sheet: state.sheet || undefined,
        workbook_name: state.workbook || undefined,
        engine: state.engine,
      },
    });
    const payload = parseToolResult(res);
    if (payload?.error) {
      showError(payload.error);
    } else if (payload) {
      renderAll(payload);
    }
  } catch (err) {
    showError(`Lỗi thực hiện: ${err?.message || err}`);
  }
}

el('btn-tpl-power').onclick = () => runQuickAction('power_load_template');
el('btn-fmt-header').onclick = () => runQuickAction('format_header');
el('btn-fmt-border').onclick = () => runQuickAction('format_border');

el('btn-send-sld').onclick = async () => {
  const btn = el('btn-send-sld');
  btn.disabled = true;
  try {
    showError('');
    const args = {
      engine: state.engine,
      sheet: state.sheet || undefined,
      workbook_name: state.workbook || undefined,
    };
    if (state.selectedKeys.size > 0) {
      const rows = Array.from(state.selectedKeys).map((k) => parseCellKey(k).r + 1);
      args.row_start = Math.min(...rows);
      args.row_end = Math.max(...rows);
    }
    el('ai-hint').textContent = 'Đang đọc tủ đang bôi đen và gửi sang Tab Sơ đồ đơn tuyến...';
    const res = await app.callServerTool({
      name: 'app_send_selection_to_sld',
      arguments: args,
    });
    const payload = parseToolResult(res);
    if (payload?.error) {
      showError(payload.error);
      return;
    }
    if (payload?.summary) {
      el('ai-hint').textContent = `✓ ${payload.summary}`;
    }
  } catch (err) {
    showError(`Không gửi được tủ sang SLD: ${err?.message || err}`);
  } finally {
    btn.disabled = false;
  }
};

el('btn-apply-rev').onclick = async () => {
  const btn = el('btn-apply-rev');
  btn.disabled = true;
  try {
    showError('');
    el('ai-hint').textContent = 'Đang nạp file thay đổi, bảo toàn công thức và tạo Note đỏ...';
    const res = await app.callServerTool({
      name: 'app_apply_revision_file',
      arguments: {
        sheet: state.sheet || undefined,
        workbook_name: state.workbook || undefined,
        engine: state.engine,
      },
    });
    const payload = parseToolResult(res);
    if (payload?.cancelled) {
      el('ai-hint').textContent = 'Đã hủy nạp file thay đổi.';
      return;
    }
    if (payload?.need_api_key) {
      el('key-row').classList.remove('hidden');
      showError(payload.error);
      return;
    }
    if (payload?.error) {
      showError(payload.error);
      return;
    }
    if (payload) {
      setRevisionMarks(payload.revision_marks || payload.revision_report?.marks || []);
      renderAll(payload);
      if (payload.ai_summary) {
        el('ai-hint').textContent = `✓ ${payload.ai_summary}`;
      }
      const firstRev = document.querySelector('#grid-container td.rev-changed');
      if (firstRev) {
        firstRev.scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' });
      }
    }
  } catch (err) {
    showError(`Lỗi nạp file đổi: ${err?.message || err}`);
  } finally {
    btn.disabled = false;
  }
};

el('btn-clear-rev').onclick = async () => {
  const btn = el('btn-clear-rev');
  btn.disabled = true;
  try {
    showError('');
    const rangeRef = formatSelectionAddress(state.selectedKeys);
    const args = {
      sheet: state.sheet || undefined,
      workbook_name: state.workbook || undefined,
      engine: state.engine,
    };
    if (rangeRef && !rangeRef.includes('+') && !rangeRef.includes(',')) {
      args.range_ref = rangeRef;
    }
    const res = await app.callServerTool({
      name: 'app_clear_revision_marks',
      arguments: args,
    });
    const payload = parseToolResult(res);
    if (payload?.error) {
      showError(payload.error);
      return;
    }
    if (payload) {
      if (state.selectedKeys.size > 0 && args.range_ref) {
        for (const k of state.selectedKeys) state.revisionMarks.delete(k);
      } else {
        state.revisionMarks.clear();
      }
      renderAll(payload);
      if (payload.ai_summary) el('ai-hint').textContent = `✓ ${payload.ai_summary}`;
    }
  } catch (err) {
    showError(`Lỗi xóa màu Note đỏ: ${err?.message || err}`);
  } finally {
    btn.disabled = false;
  }
};

async function callSetTemplate(args) {
  try {
    showError('');
    const res = await app.callServerTool({
      name: 'app_set_template',
      arguments: args,
    });
    const payload = parseToolResult(res);
    if (payload?.error) {
      showError(payload.error);
      return;
    }
    if (payload) {
      if (state.data) state.data.template = payload.template ?? null;
      renderTemplateBadge(payload.template ?? null);
    }
  } catch (err) {
    showError(`Lỗi nạp file mẫu: ${err?.message || err}`);
  }
}

el('btn-load-tpl').onclick = async () => {
  const path = el('tpl-path').value.trim();
  if (!path) {
    try {
      showError('');
      const res = await app.callServerTool({
        name: 'app_pick_and_load_file',
        arguments: { mode: 'template', engine: state.engine },
      });
      const payload = parseToolResult(res);
      if (payload?.error) return showError(payload.error);
      if (payload?.cancelled) return;
      if (payload?.picked_path) el('tpl-path').value = payload.picked_path;
      if (payload) {
        if (state.data) state.data.template = payload.template ?? null;
        renderTemplateBadge(payload.template ?? null);
      }
    } catch (err) {
      showError(`Lỗi chọn file mẫu: ${err?.message || err}`);
    }
    return;
  }
  callSetTemplate({ path });
};

el('btn-active-tpl').onclick = () => {
  callSetTemplate({
    from_active: true,
    sheet: state.sheet || undefined,
    workbook_name: state.workbook || undefined,
    engine: state.engine,
  });
};

el('btn-clear-tpl').onclick = () => {
  callSetTemplate({ clear: true });
};

el('btn-clone-tpl').onclick = async () => {
  const btn = el('btn-clone-tpl');
  btn.disabled = true;
  try {
    showError('');
    el('ai-hint').textContent = 'Đang sao chép sheet mẫu sang Excel/WPS...';
    const res = await app.callServerTool({
      name: 'app_clone_template',
      arguments: {
        workbook_name: state.workbook || undefined,
        engine: state.engine,
      },
    });
    const payload = parseToolResult(res);
    if (payload?.error) {
      showError(payload.error);
      return;
    }
    if (payload) {
      state.sheet = '';
      renderAll(payload);
    }
  } catch (err) {
    showError(`Lỗi tạo sheet giống mẫu: ${err?.message || err}`);
  } finally {
    btn.disabled = false;
  }
};

app.ontoolresult = (result) => {
  const payload = parseToolResult(result);
  if (payload) {
    renderAll(payload);
  }
};

app.onhostcontextchanged = (ctx) => {
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
};

(async () => {
  try {
    await app.connect();
    const ctx = app.getHostContext();
    if (ctx?.theme) applyDocumentTheme(ctx.theme);
    if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);

    const caps = app.getHostCapabilities();
    if (caps?.updateModelContext) {
      el('btn-send-ai').classList.remove('hidden');
    }

    // Initial load if opened directly without prior tool result
    if (!state.data) {
      await refreshState();
    }

    // Auto-detect when user opens Excel/WPS after opening Excel Studio
    setInterval(() => {
      const st = state.data?.status;
      const hasWb = Boolean(st?.excel?.workbooks?.length || st?.wps?.workbooks?.length);
      if (!hasWb) {
        refreshState();
      }
    }, 3000);
  } catch (err) {
    showError(`Lỗi kết nối UI host: ${err?.message || err}`);
  }
})();
