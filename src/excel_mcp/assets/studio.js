const $ = (id) => document.getElementById(id);
const ready = new Promise((resolve) => {
  if (window.pywebview?.api) resolve();
  else window.addEventListener('pywebviewready', resolve, { once: true });
});
const excel = $('excel-frame');
const designView = $('design');
let design = { source: '', cabinets: [], warnings: [] };
let active = 0;
let activeLoad = -1;
let cabinetTemplate;
let busy = false;
let dirty = false;
let draftRevision = 0;

const cabinetFields = [['name', 'Tên tủ'], ['incoming', 'Nguồn cấp'], ['voltage', 'Điện áp (U dây/U pha)'],
  ['ks', 'Hệ số Ks'], ['form', 'Form tủ'], ['main_type', 'CB tổng (Loại-Cực)'], ['main_in', 'Dòng định mức (A)'],
  ['mba_kva', 'Công suất MBA (kVA)'], ['main_length', 'Dài dây nguồn (m)'], ['ip', 'Cấp bảo vệ (IP)']];
const extraFields = [['description', 'Mô tả'], ['place', 'Vị trí'], ['isc', 'Isc'],
  ['main_icu', 'Icu CB tổng'], ['incoming_option', 'Đo lường nguồn']];
const loadFields = [['id', 'Mã lộ'], ['name', 'Thiết bị'], ['phase', 'Pha'], ['power', 'P đặt (kW)', 'number'],
  ['breaker_label', 'CB'], ['block', 'Block'], ['wire_type', 'Loại dây'], ['wire_size', 'Tiết diện'],
  ['cable', 'Cáp'], ['group', 'Nhóm RCCB'], ['starter', 'Khởi động']];
const extraLoadFields = [['demand', 'Ptt (kW)', 'number'], ['voltage', 'U (V)', 'number'],
  ['power_factor', 'Cosφ', 'number'], ['current', 'Itt (A)', 'number'], ['icu', 'Icu CB']];
const rccbRatings = ['16', '25', '32', '40', '50', '63', '100'];
const fieldOptions = {
  phase: ['R', 'Y', 'B', 'RYB', 'RYBN'],
  form: ['1', '2A', '2B', '3A', '3B', '4A', '4B'],
  ip: ['30', '31', '42', '44', '54', '55', '65'],
  incoming_option: ['NONE', 'MM', 'VOLT'],
  block: ['CB', 'RCCB', 'RCBO'],
  wire_type: ['Dây đơn', 'Dây CO'],
  wire_size: ['1.5', '2.5', '4', '6', '10', '16', '25', '35', '50', '70', '95', '120', '150', '185', '240'],
  starter: ['NONE', 'VFD', 'DOL', 'S/D'],
};
const presets = [
  ['lighting', 'L', 'Chiếu sáng', 1, 0.95, 'MCB', 16, '15 kA', '3x1C-1.5mm² Cu/PVC'],
  ['socket', 'S', 'Ổ cắm', 2, 0.9, 'RCBO', 16, '30 mA', '3C-2.5mm² Cu/PVC/PVC'],
  ['hvac', 'AC', 'Điều hòa', 2.5, 0.85, 'MCB', 20, '15 kA', '3C-4mm² Cu/XLPE/PVC'],
  ['motor', 'M', 'Động cơ', 5, 0.85, 'MCCB', 25, '15 kA', '4C-4mm² Cu/XLPE/PVC'],
];

function showTab(showDesign) {
  designView.hidden = !showDesign;
  excel.hidden = showDesign;
  for (const [button, selected] of [[$('excel-tab'), !showDesign], [$('design-tab'), showDesign]]) {
    button.classList.toggle('active', selected);
    button.setAttribute('aria-pressed', selected);
  }
}

$('excel-tab').onclick = () => showTab(false);
$('design-tab').onclick = () => showTab(true);

function status(message = '', error = false) {
  const box = $('status');
  box.textContent = message || 'Sẵn sàng · Chỉnh thông số tủ và lộ, rồi vẽ CAD hoặc xuất Excel.';
  box.classList.toggle('error', error);
}

function confirmAction(message, { title = 'Xác nhận thao tác', okText = 'Xác nhận', danger = false } = {}) {
  const dialog = $('confirm-dialog');
  if (!dialog || typeof dialog.showModal !== 'function') {
    return Promise.resolve(window.confirm(message));
  }
  return new Promise((resolve) => {
    $('confirm-title').textContent = title;
    $('confirm-message').textContent = message;
    const okBtn = $('confirm-ok');
    const cancelBtn = $('confirm-cancel');
    okBtn.textContent = okText;
    okBtn.className = danger ? 'danger' : 'primary';
    let settled = false;
    const finish = (accepted) => {
      if (settled) return;
      settled = true;
      if (dialog.open) dialog.close();
      resolve(accepted);
    };
    okBtn.onclick = (e) => { e.preventDefault(); finish(true); };
    cancelBtn.onclick = (e) => { e.preventDefault(); finish(false); };
    dialog.oncancel = (e) => { e.preventDefault(); finish(false); };
    dialog.onclose = () => finish(false);
    try {
      if (dialog.open) dialog.close();
      dialog.returnValue = 'cancel';
      dialog.showModal();
    } catch {
      finish(window.confirm(message));
    }
  });
}

function markEdited() {
  dirty = true;
  draftRevision++;
}

function renderOptions() {
  const container = $('cabinets');
  container.replaceChildren();
  design.cabinets.forEach((cabinet, index) => {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'cabinet-option';
    button.classList.toggle('active', index === active);
    button.setAttribute('aria-pressed', index === active);
    button.textContent = cabinet.name || 'Tủ mới';
    button.title = [cabinet.sheet, `${cabinet.loads.length} lộ`].filter(Boolean).join(' · ');
    button.onclick = () => {
      active = index;
      activeLoad = -1;
      render();
    };
    container.appendChild(button);
  });
}

function cableFor(load) {
  const cores = load.phase === 'RYBN' ? 5 : load.phase === 'RYB' ? 4 : 3;
  const size = Number(String(load.wire_size || '').replace(',', '.'));
  if (!load.wire_type || !load.phase || !(size > 0)) return null;
  const single = load.wire_type === 'Dây đơn';
  const insulation = single ? (size >= 10 ? 'Cu/XLPE/PVC' : 'Cu/PVC') : (size <= 2.5 ? 'Cu/PVC/PVC' : 'Cu/XLPE/PVC');
  return `${cores}${single ? 'x1C' : 'C'}-${size}mm² ${insulation}`;
}

function editor(field, label, object, type, row) {
  let input;
  const cabinet = design.cabinets[active];
  const inferredCurrent = { R: 'current_r', Y: 'current_y', B: 'current_b', RYB: 'current_3p', RYBN: 'current_3p' };
  let value = object[field];
  if (field === 'current') value ??= object[inferredCurrent[object.phase]];
  if (field === 'breaker_label') value = [object.breaker_type, object.breaker].filter(Boolean).join(' ');
  if (field === 'wire_type' && !value && /^\d+(?:x1C|C)-/i.test(object.cable || '')) {
    value = /x1C/i.test(object.cable) ? 'Dây đơn' : 'Dây CO';
  }
  if (field === 'wire_size' && !value) value = object.cable?.match(/-(\d+(?:[.,]\d+)?)/)?.[1];
  const options = field === 'group'
    ? [...new Set([...Object.keys(cabinet?.rccbs || {}), ...rccbRatings.map((amps) => `RCCB 2P ${amps}A`)])]
    : fieldOptions[field];
  if (options) {
    input = document.createElement('select');
    const choices = [...new Set(['', ...options, ...(value ? [value] : [])])];
    for (const choice of choices) {
      const option = document.createElement('option');
      option.value = choice;
      option.textContent = choice || (field === 'phase' ? 'Chọn' : '—');
      input.appendChild(option);
    }
  } else {
    input = document.createElement('input');
    input.type = type || 'text';
    if (type === 'number') input.step = 'any';
  }
  input.value = value ?? '';
  input.setAttribute('aria-label', label);
  input.setAttribute('data-field', field);
  input.oninput = () => {
    if (field === 'breaker_label') {
      const match = input.value.trim().match(/^(ACB|MCCB|RCBO|RCCB|MCB)(-\dP)?\s*(.*)$/i);
      object.breaker_type = match ? (match[1] + (match[2] || '')).toUpperCase() : '';
      object.breaker = match ? match[3] : input.value.trim();
    } else {
      object[field] = input.value;
    }
    if (field === 'group' && input.value && !cabinet.rccbs[input.value]) {
      const match = input.value.match(/^RCCB 2P (\d+)A$/);
      if (match) cabinet.rccbs[input.value] = { TAG1: '30 mA', TAG2: 'RCCB-2P', TAG3: `${match[1]} A`, BLK: 'RCCB' };
    }
    if (row && ['phase', 'wire_size', 'wire_type'].includes(field)) {
      const spec = row.querySelector('[data-field="wire_size"]');
      const kind = row.querySelector('[data-field="wire_type"]');
      object.wire_size = spec.value;
      object.wire_type = kind.value;
      const cable = cableFor(object);
      if (cable !== null) {
        object.cable = cable;
        row.querySelector('[data-field="cable"]').value = cable;
      }
    }
    markEdited();
    if (object === cabinet && field === 'name') renderOptions();
    if (field === 'power' || field === 'ks') renderPower();
  };
  return input;
}

function renderPower() {
  const cabinet = design.cabinets[active];
  const installed = cabinet?.loads.reduce((sum, load) => sum + (Number(load.power) || 0), 0) ?? 0;
  const ks = Number(String(cabinet?.ks ?? '').replace(',', '.'));
  $('installed-power').textContent = `${installed.toFixed(2)} kW`;
  $('cabinet-power').textContent = ks > 0 ? `${(installed * ks).toFixed(2)} kW` : '—';
}

function renderFields(id, fields, object) {
  $(id).replaceChildren(...(object ? fields.map(([field, name, type]) => {
    const label = document.createElement('label');
    label.append(name, editor(field, name, object, type));
    return label;
  }) : []));
}

function selectLoad(index) {
  activeLoad = index;
  const load = design.cabinets[active]?.loads[index];
  const body = document.querySelector('#loads tbody');
  Array.from(body.children).forEach((row, position) => row.classList.toggle('selected', position === index));
  $('load-details-title').textContent = load?.id ? `Thông số lộ ${load.id}` : 'Thông số lộ được chọn';
  $('load-details').hidden = !load;
  renderFields('load-extra-fields', extraLoadFields, load);
  updateButtons();
}

function updateButtons() {
  const cabinet = design.cabinets[active];
  const noCabinet = !cabinet;
  for (const id of ['read-workbook', 'read-active', 'add-cabinet', 'load-sample']) $(id).disabled = busy;
  $('reload').disabled = busy || !design.source;
  for (const id of ['export', 'remove-cabinet', 'add-load', 'quick-append', 'quick-replace']) {
    $(id).disabled = busy || noCabinet;
  }
  const selected = Boolean(cabinet?.loads[activeLoad]);
  $('move-up').disabled = busy || !selected || activeLoad === 0;
  $('move-down').disabled = busy || !selected || activeLoad >= cabinet.loads.length - 1;
  $('delete-load').disabled = busy || !selected;
  $('draw').disabled = busy || noCabinet || !cabinet.loads.length;
}

function render() {
  const cabinet = design.cabinets[active];
  $('source').textContent = design.source.split(/[\\/]/).at(-1) || 'Bản thiết kế mới';
  $('source').title = design.source;
  renderOptions();
  renderFields('cabinet-fields', cabinetFields, cabinet);
  renderFields('extra-fields', extraFields, cabinet);
  renderPower();
  const head = document.querySelector('#loads thead');
  const body = document.querySelector('#loads tbody');
  head.replaceChildren();
  const header = head.insertRow();
  for (const [, label] of loadFields) {
    const cell = document.createElement('th');
    cell.textContent = label;
    cell.scope = 'col';
    header.appendChild(cell);
  }
  body.replaceChildren();
  cabinet?.loads.forEach((load, index) => {
    const row = body.insertRow();
    if (load.is_changed) {
      row.style.backgroundColor = 'rgba(220, 38, 38, 0.22)';
      row.style.boxShadow = 'inset 4px 0 0 #ef4444';
      row.title = 'Lộ có thay đổi (Note đỏ từ Excel) — sẽ được đánh dấu trên layer E-SLD-REV khi vẽ CAD';
    }
    loadFields.forEach(([field, label, type]) => row.insertCell().append(editor(field, label, load, type, row)));
    row.onclick = row.onfocusin = () => { if (activeLoad !== index) selectLoad(index); };
  });
  selectLoad(activeLoad);
}

async function run(action, params, { replace = false, sync = false, message = '' } = {}) {
  if (busy) return;
  if (replace && dirty && !sync && !(await confirmAction('Thay bản thiết kế đang chỉnh bằng dữ liệu từ workbook?', {
    title: 'Nạp lại dữ liệu', okText: 'Thay thế',
  }))) return;
  const revision = draftRevision;
  const selection = design.cabinets[active];
  busy = true;
  updateButtons();
  const busyLabels = {
    pick: 'Đang mở hộp thoại chọn file Excel…',
    active: 'Đang đọc workbook đang mở từ Excel/WPS…',
    read: 'Đang nạp lại dữ liệu từ file Excel…',
    sample: 'Đang tải dữ liệu mẫu…',
    export: 'Đang xuất file Excel…',
    draw: 'Đang gửi sơ đồ sang AutoCAD…',
  };
  status(busyLabels[action] || 'Đang xử lý…');
  try {
    await ready;
    const result = await window.pywebview.api.design_action(action, params || {});
    if (result.error) throw new Error(result.error);
    if (result.cancelled) return;
    if (result.design) {
      if (revision !== draftRevision) {
        status('Bản thiết kế đang được chỉnh. Bấm “Nạp lại” khi bạn muốn lấy dữ liệu từ workbook.');
        return;
      }
      design = result.design;
      if (action === 'sample') cabinetTemplate = structuredClone(design.cabinets[0]);
      dirty = false;
      active = Math.max(0, design.cabinets.findIndex((c) => c.name === selection?.name && c.sheet === selection?.sheet));
      activeLoad = -1;
      render();
      const warnings = design.warnings || [];
      status([message, ...warnings.slice(0, 4), warnings.length > 4 ? `Còn ${warnings.length - 4} dòng có lỗi Excel.` : '']
        .filter(Boolean).join('\n'));
    } else {
      status(result.message);
    }
  } catch (error) {
    status(error.message || String(error), true);
  } finally {
    busy = false;
    updateButtons();
  }
}

$('read-workbook').onclick = () => run('pick', null, { replace: true });
$('read-active').onclick = () => run('active', null, { replace: true });
$('reload').onclick = () => run('read', { path: design.source }, { replace: true });
$('load-sample').onclick = () => run('sample', null, { replace: true });
$('export').onclick = () => run('export', { design });
$('draw').onclick = () => run('draw', { cabinets: $('draw-all').checked ? design.cabinets : [design.cabinets[active]],
  unit: $('unit').value });
$('add-cabinet').onclick = () => {
  const names = new Set(design.cabinets.map((cabinet) => cabinet.name));
  let next = design.cabinets.length + 1;
  while (names.has(`DB-NEW-${next}`)) next++;
  const cabinet = structuredClone(cabinetTemplate || { loads: [], rccbs: {} });
  cabinet.name = `DB-NEW-${next}`;
  design.cabinets.push(cabinet);
  active = design.cabinets.length - 1;
  activeLoad = -1;
  markEdited();
  render();
};
$('remove-cabinet').onclick = async () => {
  if (!(await confirmAction('Xóa tủ và toàn bộ các lộ của tủ khỏi bản thiết kế đang chỉnh?', {
    title: 'Xóa tủ điện', okText: 'Xóa tủ', danger: true,
  }))) return;
  design.cabinets.splice(active, 1);
  active = Math.max(0, Math.min(active, design.cabinets.length - 1));
  activeLoad = -1;
  markEdited();
  render();
};
$('add-load').onclick = () => {
  const cabinet = design.cabinets[active];
  const ids = new Set(cabinet.loads.map((load) => load.id));
  let next = cabinet.loads.length + 1;
  while (ids.has(`L${next}`)) next++;
  cabinet.loads.push({ id: `L${next}`, name: `LOAD ${next}`, phase: 'Y', power: 1.5, voltage: 230,
    power_factor: 0.9, breaker_type: 'MCB', breaker: '16A', block: 'CB', wire_type: 'Dây CO', wire_size: '2.5',
    cable: '3C-2.5mm² Cu/PVC', starter: 'NONE' });
  activeLoad = cabinet.loads.length - 1;
  markEdited();
  render();
  document.querySelector('#loads tbody tr:last-child input')?.focus();
};

function moveLoad(offset) {
  const loads = design.cabinets[active].loads;
  const destination = activeLoad + offset;
  if (!loads[activeLoad] || destination < 0 || destination >= loads.length) return;
  const [load] = loads.splice(activeLoad, 1);
  loads.splice(destination, 0, load);
  activeLoad = destination;
  markEdited();
  render();
  document.querySelector('#loads tbody').children[activeLoad]?.scrollIntoView({ block: 'nearest' });
}

$('move-up').onclick = () => moveLoad(-1);
$('move-down').onclick = () => moveLoad(1);
$('delete-load').onclick = () => {
  const loads = design.cabinets[active].loads;
  if (!loads[activeLoad]) return;
  loads.splice(activeLoad, 1);
  activeLoad = Math.min(activeLoad, loads.length - 1);
  markEdited();
  render();
};

$('quick-loads').onsubmit = async (event) => {
  event.preventDefault();
  const form = new FormData(event.currentTarget);
  if (presets.every(([field]) => Number(form.get(field)) === 0)) return;
  const cabinet = design.cabinets[active];
  const replace = event.submitter?.id === 'quick-replace';
  if (replace && cabinet.loads.length && !(await confirmAction('Thay danh sách lộ hiện tại bằng các lộ tạo nhanh?', {
    title: 'Tạo bảng lộ mới', okText: 'Tạo mới',
  }))) return;
  if (replace) {
    cabinet.loads = [];
    activeLoad = -1;
  }
  const ids = new Set(cabinet.loads.map((load) => load.id));
  let phaseIndex = cabinet.loads.filter((load) => ['R', 'Y', 'B'].includes(load.phase)).length;
  for (const [field, prefix, label, power, factor, breakerType, breaker, icu, cable] of presets) {
    let next = 1;
    for (let index = 0; index < Number(form.get(field)); index++) {
      while (ids.has(`${prefix}${next}`)) next++;
      const id = `${prefix}${next}`;
      const phase = field === 'motor' ? 'RYB' : ['R', 'Y', 'B'][phaseIndex++ % 3];
      ids.add(id);
      cabinet.loads.push({ id, name: `${label} ${next}`, phase, power, voltage: phase === 'RYB' ? 400 : 230,
        power_factor: factor, breaker_type: breakerType, breaker, icu, cable,
        block: breakerType === 'RCBO' ? 'RCBO' : 'CB', starter: 'NONE' });
    }
  }
  markEdited();
  render();
};

function normalizedPath(path) {
  return path?.replaceAll('\\', '/').toLowerCase();
}

function workbookSaved(result) {
  if (result.isError) return;
  const info = JSON.parse(result.content[0].text);
  if (!info.saved || !design.source || normalizedPath(info.full_name) !== normalizedPath(design.source)) return;
  if (dirty || busy) {
    status('Workbook đã được lưu. Bấm “Nạp lại” nếu bạn muốn thay bản thiết kế đang chỉnh.');
    return;
  }
  void run('read', { path: info.full_name }, { sync: true, message: 'Đã cập nhật tủ và lộ theo workbook vừa lưu.' });
}

function receiveCabinetFromExcel(result) {
  if (result?.isError) return;
  const payload = result?.structuredContent || (() => {
    try { return JSON.parse(result?.content?.[0]?.text || '{}'); } catch { return null; }
  })();
  const incoming = payload?.cabinet;
  if (!incoming) return;

  const uidKey = String(incoming.panel_uid || incoming.name || '').trim().toLowerCase();
  const nameKey = String(incoming.name || '').trim().toLowerCase();
  const existingIdx = design.cabinets.findIndex((c) => {
    const cUid = String(c.panel_uid || c.name || '').trim().toLowerCase();
    const cName = String(c.name || '').trim().toLowerCase();
    return (uidKey && cUid === uidKey) || (nameKey && cName === nameKey);
  });

  if (existingIdx >= 0) {
    design.cabinets[existingIdx] = incoming;
    active = existingIdx;
  } else {
    design.cabinets.push(incoming);
    active = design.cabinets.length - 1;
  }
  if (payload.source) design.source = payload.source;
  activeLoad = -1;
  dirty = false;
  render();
  showTab(true);
  const warnings = payload.warnings || [];
  status([payload.summary, ...warnings.slice(0, 4)].filter(Boolean).join('\n'));
}

window.addEventListener('message', async (event) => {
  const request = event.data;
  if (event.source !== excel.contentWindow || event.origin !== window.location.origin ||
      !request?.method || request.id === undefined) return;
  const reply = (body) => event.source.postMessage(
    { jsonrpc: '2.0', id: request.id, ...body }, event.origin === 'null' ? '*' : event.origin,
  );
  try {
    if (request.method === 'ui/initialize') {
      reply({ result: { protocolVersion: request.params.protocolVersion,
        hostInfo: { name: 'electrical-design-studio', version: '1.0.0' },
        hostCapabilities: { serverTools: {} }, hostContext: { theme: 'light' } } });
    } else if (request.method === 'tools/call') {
      await ready;
      const result = await window.pywebview.api.call_tool(request.params.name, request.params.arguments || {});
      reply({ result });
      if (request.params.name === 'excel_save_workbook') workbookSaved(result);
      if (request.params.name === 'app_send_selection_to_sld') receiveCabinetFromExcel(result);
    } else if (request.method === 'ping') {
      reply({ result: {} });
    } else {
      reply({ error: { code: -32601, message: 'Method not found: ' + request.method } });
    }
  } catch (error) {
    reply({ error: { code: -32000, message: String(error.message || error) } });
  }
});

excel.src = 'app.html';
render();
void run('sample');
