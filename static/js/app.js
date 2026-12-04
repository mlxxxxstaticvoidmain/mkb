(() => {
  const form = document.getElementById('actForm');
  const templateSelect = document.getElementById('templateSelect');
  const itemsBody = document.getElementById('itemsBody');
  const addItemBtn = document.getElementById('addItemBtn');
  const itemRowTpl = document.getElementById('itemRowTpl');
  const statusArea = document.getElementById('statusArea');
  const generateBtn = document.getElementById('generateBtn');
  const todayPill = document.getElementById('todayPill');

  const sumTemplate = document.getElementById('sumTemplate');
  const sumAct = document.getElementById('sumAct');
  const sumRecipient = document.getElementById('sumRecipient');
  const sumItems = document.getElementById('sumItems');

  function pad(n) { return String(n).padStart(2, '0'); }

  function todayISO() {
    const d = new Date();
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  }

  function todayHuman() {
    return new Date().toLocaleDateString('ru-RU', { day: '2-digit', month: 'long', year: 'numeric' });
  }

  function setStatus(type, msg) {
    statusArea.innerHTML = '';
    if (!msg) return;
    const div = document.createElement('div');
    div.className = `status status-${type}`;
    div.textContent = msg;
    statusArea.appendChild(div);
  }

  function renumberRows() {
    [...itemsBody.querySelectorAll('.item-row')].forEach((row, i) => {
      const n = row.querySelector('.cell-n');
      if (n) n.textContent = String(i + 1);
    });
    updateSummary();
  }

  function addRow(values = {}) {
    const frag = itemRowTpl.content.cloneNode(true);
    const row = frag.querySelector('.item-row');
    row.querySelectorAll('[data-field]').forEach(input => {
      const f = input.dataset.field;
      if (values[f] !== undefined) input.value = values[f];
      input.addEventListener('input', updateSummary);
    });
    row.querySelector('.remove-row').addEventListener('click', () => {
      row.remove();
      if (!itemsBody.querySelector('.item-row')) addRow();
      renumberRows();
    });
    itemsBody.appendChild(row);
    renumberRows();
  }

  function getItems() {
    return [...itemsBody.querySelectorAll('.item-row')].map(row => {
      const obj = {};
      row.querySelectorAll('[data-field]').forEach(input => { obj[input.dataset.field] = input.value.trim(); });
      return obj;
    }).filter(it => it.name || it.serial || it.inventory || it.note);
  }

  function updateSummary() {
    const tplOpt = templateSelect.options[templateSelect.selectedIndex];
    sumTemplate.textContent = tplOpt && tplOpt.value ? tplOpt.textContent.trim() : '—';
    const num = form.elements['act_number'].value.trim();
    const date = form.elements['act_date'].value;
    sumAct.textContent = num || date ? [num ? `№ ${num}` : 'Без номера', date ? date.split('-').reverse().join('.') : ''].filter(Boolean).join(', ') : '—';
    const fio = form.elements['recipient_fio'].value.trim();
    sumRecipient.textContent = fio || '—';
    sumItems.textContent = String(getItems().length);
  }

  async function loadTemplates() {
    try {
      const res = await fetch('/api/templates');
      const data = await res.json();
      templateSelect.innerHTML = '';
      const templates = data.templates || [];
      if (!templates.length) {
        const opt = document.createElement('option');
        opt.value = '';
        opt.textContent = 'Шаблоны не найдены (добавьте .docx в docx_templates/)';
        templateSelect.appendChild(opt);
        return;
      }
      for (const tpl of templates) {
        const opt = document.createElement('option');
        opt.value = tpl.id;
        opt.textContent = tpl.name;
        templateSelect.appendChild(opt);
      }
    } catch (e) {
      templateSelect.innerHTML = '<option value="">Ошибка загрузки шаблонов</option>';
    }
    updateSummary();
  }

  function collectPayload() {
    const fd = new FormData(form);
    const payload = Object.fromEntries(fd.entries());
    payload.items = [...itemsBody.querySelectorAll('.item-row')].map(row => {
      const obj = {};
      row.querySelectorAll('[data-field]').forEach(input => { obj[input.dataset.field] = input.value.trim(); });
      return obj;
    });
    return payload;
  }

  function filenameFromDisposition(header, fallback) {
    if (!header) return fallback;
    const m = /filename\*=UTF-8''([^;]+)|filename="?([^";]+)"?/i.exec(header);
    const raw = m ? (m[1] || m[2]) : '';
    if (!raw) return fallback;
    try { return decodeURIComponent(raw); } catch { return raw; }
  }

  async function generate(e) {
    e.preventDefault();
    setStatus('', '');
    const payload = collectPayload();

    if (!payload.template_id) {
      setStatus('error', 'Выберите шаблон акта.');
      templateSelect.focus();
      return;
    }

    generateBtn.disabled = true;
    generateBtn.innerHTML = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10" opacity=".25"/><path d="M22 12a10 10 0 0 0-10-10"/></svg> Формирование...';
    setStatus('loading', 'Формирую документ...');

    try {
      const res = await fetch('/api/generate', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
      });

      const ct = (res.headers.get('Content-Type') || '').toLowerCase();
      if (!res.ok || ct.includes('application/json')) {
        const err = await res.json().catch(() => ({}));
        throw new Error(err.error || `Ошибка сервера (${res.status})`);
      }

      const blob = await res.blob();
      const name = filenameFromDisposition(res.headers.get('Content-Disposition'), 'akt.docx');
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = name;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      setStatus('ok', `Документ сформирован: ${name}`);
    } catch (err) {
      setStatus('error', err.message || 'Не удалось сформировать документ.');
    } finally {
      generateBtn.disabled = false;
      generateBtn.innerHTML = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M12 18v-6M9 15l3 3 3-3"/></svg> Сформировать DOCX';
    }
  }

  // Init
  todayPill.textContent = todayHuman();
  const dateInput = form.elements['act_date'];
  if (!dateInput.value) dateInput.value = todayISO();

  addItemBtn.addEventListener('click', () => addRow());
  form.addEventListener('submit', generate);
  form.addEventListener('input', updateSummary);
  templateSelect.addEventListener('change', updateSummary);

  addRow();
  loadTemplates();
})();
