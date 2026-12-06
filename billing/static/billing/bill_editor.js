(function () {
  // Navbar dropdown toggles
  function closeAllNavDropdowns(except) {
    document.querySelectorAll('.nav-dropdown.open').forEach((dd) => {
      if (dd !== except) {
        dd.classList.remove('open');
        const btn = dd.querySelector('.nav-dropdown-toggle');
        if (btn) btn.setAttribute('aria-expanded', 'false');
      }
    });
  }

  document.addEventListener('click', (e) => {
    const toggle = e.target.closest('.nav-dropdown-toggle');
    if (toggle) {
      e.preventDefault();
      const dd = toggle.closest('.nav-dropdown');
      const willOpen = dd && !dd.classList.contains('open');
      closeAllNavDropdowns(dd);
      if (dd) {
        dd.classList.toggle('open', willOpen);
        toggle.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
      }
      return;
    }
    if (!e.target.closest('.nav-dropdown')) {
      closeAllNavDropdowns(null);
    }
  });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      closeAllNavDropdowns(null);
    }
  });

  function getCsrfToken() {
    const meta = document.querySelector('meta[name="csrf-token"]');
    return meta ? meta.getAttribute('content') : '';
  }

  let saveTimer = null;
  function flashSave(text) {
    const el = document.getElementById('save-indicator');
    if (!el) return;
    el.textContent = text || 'Saved';
    el.classList.add('show');
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => el.classList.remove('show'), 1400);
  }

  function formatINR(numStr) {
    const num = parseFloat(numStr || '0');
    if (isNaN(num)) return '0.00';
    const neg = num < 0 ? '-' : '';
    const fixed = Math.abs(num).toFixed(2);
    const parts = fixed.split('.');
    let intPart = parts[0];
    const decPart = parts[1];
    if (intPart.length > 3) {
      const last3 = intPart.slice(-3);
      let rest = intPart.slice(0, -3);
      const groups = [];
      while (rest.length > 2) {
        groups.unshift(rest.slice(-2));
        rest = rest.slice(0, -2);
      }
      if (rest) groups.unshift(rest);
      intPart = groups.join(',') + ',' + last3;
    }
    return neg + intPart + '.' + decPart;
  }

  function updateSummaryKPIs(summary) {
    if (!summary) return;
    const map = {
      'kpi-subtotal': '₹ ' + formatINR(summary.subtotal_amount),
      'kpi-gst': '₹ ' + formatINR((parseFloat(summary.sgst_amount) + parseFloat(summary.cgst_amount)).toFixed(2)),
      'kpi-grand-total': '₹ ' + formatINR(summary.grand_total),
      'kpi-steel-kg': formatINR(summary.total_steel_weight_kg) + ' kg',
      'kpi-steel-mt': summary.total_steel_weight_mt + ' MT',
      'abs-subtotal': '₹ ' + formatINR(summary.subtotal_amount),
      'abs-sgst': '₹ ' + formatINR(summary.sgst_amount),
      'abs-cgst': '₹ ' + formatINR(summary.cgst_amount),
      'abs-grand-total': '₹ ' + formatINR(summary.grand_total),
      'abs-net-payable': '₹ ' + formatINR(summary.net_payable),
    };
    Object.entries(map).forEach(([id, val]) => {
      const el = document.getElementById(id);
      if (el) el.textContent = val;
    });

    const applyTds = Boolean(summary.apply_tds);
    const tdsToggle = document.getElementById('toggle-apply-tds');
    if (tdsToggle) tdsToggle.checked = applyTds;

    const tdsRow = document.getElementById('abs-tds-row');
    if (tdsRow) tdsRow.classList.toggle('deduction-row', applyTds);

    const tdsEl = document.getElementById('abs-tds');
    if (tdsEl) {
      tdsEl.textContent = applyTds ? ('- ₹ ' + formatINR(summary.tds_amount)) : '₹ 0.00';
      tdsEl.classList.toggle('text-danger', applyTds);
      tdsEl.classList.toggle('text-muted', !applyTds);
    }

    const netRow = document.getElementById('abs-net-payable-row');
    if (netRow) netRow.style.display = applyTds ? '' : 'none';

    const grandSub = document.getElementById('kpi-grand-sub');
    if (grandSub) {
      if (applyTds) {
        grandSub.innerHTML = 'Less 1% TDS: -₹ ' + formatINR(summary.tds_amount) + ' • Net: <strong>₹ ' + formatINR(summary.net_payable) + '</strong>';
      } else {
        grandSub.textContent = 'Incl. GST (No TDS cut)';
      }
    }
  }

  async function postJson(url, payload) {
    const resp = await fetch(url, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-CSRFToken': getCsrfToken(),
        'X-Requested-With': 'XMLHttpRequest',
        'Accept': 'application/json',
      },
      body: JSON.stringify(payload),
    });
    if (resp.status === 401) {
      const data = await resp.json().catch(() => ({}));
      window.location.href = data.login_url || '/accounts/login/';
      throw new Error('Authentication required');
    }
    if (!resp.ok) throw new Error('Request failed');
    return resp.json();
  }

  function collectRowPayload(tr) {
    const data = {};
    tr.querySelectorAll('[data-field]').forEach((el) => {
      const field = el.getAttribute('data-field');
      if (el.type === 'checkbox') {
        data[field] = el.checked;
      } else {
        data[field] = el.value;
      }
    });
    return data;
  }

  // Safely parse bar count expression like "16x10"
  function evalCalcNos(expr) {
    if (!expr) return null;
    const cleaned = expr.replace(/[xX×]/g, '*').replace(/\s+/g, '');
    if (!/^[0-9.+\-*/()]+$/.test(cleaned)) return null;
    try {
      const val = Function('"use strict"; return (' + cleaned + ')')();
      if (typeof val === 'number' && isFinite(val)) {
        return Math.round(val * 100) / 100;
      }
    } catch (e) {
      return null;
    }
    return null;
  }

  function applyRowSaveResponse(tr, res) {
    updateSummaryKPIs(res.summary);

    // Update Abstract row values
    if (tr.classList.contains('abstract-row') && res.item) {
      const qtyDisplay = tr.querySelector('.abs-qty-display');
      const manualInput = tr.querySelector('[data-field="manual_quantity"]');
      if (qtyDisplay) qtyDisplay.textContent = formatINR(res.item.quantity);
      if (
        manualInput &&
        document.activeElement !== manualInput &&
        tr.querySelector('[data-field="source_type"]').value === 'MANUAL'
      ) {
        manualInput.value = parseFloat(res.item.quantity);
      }
      const amtEl = tr.querySelector('.abs-amount');
      if (amtEl) amtEl.textContent = '₹ ' + formatINR(res.item.amount);
    }

    // Update Measurement row & section total
    if (tr.classList.contains('measurement-row') && res.row) {
      const isHeader = Boolean(res.row.is_header);
      syncHeaderRowState(tr, isHeader, res.row.quantity);
      const qVal = parseFloat(res.row.quantity || '0');
      tr.classList.toggle('deduction-row', !isHeader && qVal < 0);
      const secCard = tr.closest('.measurement-section-card');
      if (secCard && res.section_total !== undefined) {
        const stEl = secCard.querySelector('.meas-section-total');
        if (stEl) stEl.textContent = formatINR(res.section_total);
      }
    }

    // Update Sariya row & totals
    if (tr.classList.contains('steel-row') && res.row) {
      const isHeader = Boolean(res.row.is_header);
      syncHeaderRowState(tr, isHeader, res.row.total_cutting_length);
      Object.entries(res.row.weights || {}).forEach(([dia, w]) => {
        const wEl = tr.querySelector(`.steel-w-${dia}`);
        if (wEl) wEl.textContent = !isHeader && w ? formatINR(w) : '';
      });
      updateSteelSectionTotals(tr.closest('.steel-section-card'), res);
    }

    // Update Site Quotation row rate
    if (tr.classList.contains('quotation-row') && res.item) {
      const rateInput = tr.querySelector('[data-field="rate"]');
      if (rateInput && document.activeElement !== rateInput && res.item.rate !== undefined) {
        rateInput.value = parseFloat(res.item.rate);
      }
    }

    // Update Supply Bill row amount & totals
    if (tr.classList.contains('supply-row') && res.item) {
      const amtEl = tr.querySelector('.supply-row-amount');
      if (amtEl) amtEl.textContent = '₹ ' + formatINR(res.item.amount);
      updateSupplyBillTotals(res);
    }
  }

  async function saveInlineRow(tr, silent) {
    const url = tr.getAttribute('data-update-url');
    if (!url) return false;
    const payload = collectRowPayload(tr);
    try {
      const res = await postJson(url, payload);
      delete tr.dataset.dirty;
      applyRowSaveResponse(tr, res);
      if (!silent) flashSave('Saved ✓');
      return true;
    } catch (err) {
      if (!silent) flashSave('Save failed!');
      return false;
    }
  }

  // Inline row auto-save for Abstract, Measurement, Sariya
  document.addEventListener('change', async (e) => {
    const input = e.target;
    if (!input.matches('[data-field]')) return;
    const tr = input.closest('tr[data-update-url]');
    if (!tr) return;

    // Auto-calculate No. of Bars when calc_nos changes
    if (input.getAttribute('data-field') === 'calc_nos') {
      const barsInput = tr.querySelector('[data-field="no_of_bars"]');
      const parsed = evalCalcNos(input.value);
      if (barsInput && parsed !== null) {
        barsInput.value = parsed;
      }
    }

    // Toggle manual/section inputs on Abstract source_type change
    if (input.getAttribute('data-field') === 'source_type') {
      toggleAbstractSourceInputs(tr, input.value);
    }

    await saveInlineRow(tr, false);
    if (typeof syncBillLocalBackup === 'function') syncBillLocalBackup();
  });

  // Live preview of calc_nos in "Add Steel Row" bars
  document.addEventListener('input', (e) => {
    const input = e.target;
    if (input.matches('.add-calc-nos')) {
      const form = input.closest('form');
      const barsInput = form ? form.querySelector('.add-no-bars') : null;
      const parsed = evalCalcNos(input.value);
      if (barsInput && parsed !== null) {
        barsInput.value = parsed;
      }
    }
  });

  function toggleAbstractSourceInputs(tr, sourceType) {
    const measSel = tr.querySelector('[data-field="measurement_section"]');
    const steelSel = tr.querySelector('[data-field="steel_section"]');
    const manualIn = tr.querySelector('[data-field="manual_quantity"]');
    const qtyDisp = tr.querySelector('.abs-qty-display');
    if (measSel) measSel.style.display = sourceType === 'MEASUREMENT' ? '' : 'none';
    if (steelSel) steelSel.style.display = (sourceType === 'SARIYA_KG' || sourceType === 'SARIYA_MT') ? '' : 'none';
    if (manualIn) manualIn.style.display = sourceType === 'MANUAL' ? '' : 'none';
    if (qtyDisp) qtyDisp.style.display = sourceType === 'MANUAL' ? 'none' : '';
  }

  document.querySelectorAll('tr.abstract-row').forEach((tr) => {
    const sel = tr.querySelector('[data-field="source_type"]');
    if (sel) toggleAbstractSourceInputs(tr, sel.value);
  });

  document.addEventListener('change', async (e) => {
    const tdsToggle = e.target;
    if (!tdsToggle.matches('#toggle-apply-tds')) return;
    const url = tdsToggle.getAttribute('data-url');
    try {
      const res = await postJson(url, { apply_tds: tdsToggle.checked });
      flashSave('Saved ✓');
      updateSummaryKPIs(res.summary);
    } catch (err) {
      tdsToggle.checked = !tdsToggle.checked;
      flashSave('Save failed!');
    }
  });

  function updateMeasurementSectionTotals(secCard, res) {
    updateSummaryKPIs(res.summary);
    if (secCard && res.section_total !== undefined) {
      const stEl = secCard.querySelector('.meas-section-total');
      if (stEl) stEl.textContent = formatINR(res.section_total);
    }
  }

  function updateSteelSectionTotals(secCard, res) {
    updateSummaryKPIs(res.summary);
    if (secCard) {
      Object.entries(res.section_weights || {}).forEach(([dia, w]) => {
        const el = secCard.querySelector(`.sec-w-${dia}`);
        if (el) el.textContent = formatINR(w);
      });
      if (res.section_total !== undefined) {
        const totEl = secCard.querySelector('.sec-total-weight');
        if (totEl) totEl.textContent = formatINR(res.section_total) + ' kg';
      }
    }
    Object.entries(res.bill_weights || {}).forEach(([dia, w]) => {
      const el = document.getElementById(`bill-w-${dia}`);
      if (el) el.textContent = formatINR(w);
    });
    if (res.summary && res.summary.total_steel_weight_kg !== undefined) {
      const grandSteelEl = document.getElementById('bill-w-total');
      if (grandSteelEl) grandSteelEl.textContent = formatINR(res.summary.total_steel_weight_kg);
    }
  }

  function updateAbstractTabBadge(delta) {
    const badge = document.getElementById('tab-badge-abstract');
    if (!badge) return;
    const count = document.querySelectorAll('tr.abstract-row').length;
    badge.textContent = String(count);
  }

  function syncHeaderRowState(tr, isHeader, totalTextVal) {
    if (!tr) return;
    const active = Boolean(isHeader);
    tr.classList.toggle('is-header-row', active);
    if (active) {
      tr.classList.remove('deduction-row');
    }

    const chk = tr.querySelector('[data-field="is_header"]');
    if (chk) chk.checked = active;

    const btn = tr.querySelector('.js-row-toggle-header');
    if (btn) {
      btn.classList.toggle('is-active', active);
      btn.setAttribute('aria-pressed', active ? 'true' : 'false');
    }

    const isMeas = tr.classList.contains('measurement-row');
    const isSteel = tr.classList.contains('steel-row');
    const hiddenFields = isMeas
      ? ['nos_1', 'nos_2', 'length', 'breadth', 'height']
      : isSteel
        ? ['diameter', 'calc_nos', 'shape', 'no_of_bars', 'cutting_length']
        : [];
    hiddenFields.forEach((field) => {
      const el = tr.querySelector(`[data-field="${field}"]`);
      if (!el) return;
      if (active) {
        el.setAttribute('tabindex', '-1');
      } else {
        el.removeAttribute('tabindex');
      }
    });

    const summaryCell = isMeas
      ? tr.querySelector('.meas-qty')
      : isSteel
        ? tr.querySelector('.steel-total-cl')
        : null;
    if (summaryCell) {
      if (active) {
        summaryCell.innerHTML = '<span class="header-row-badge">HEADER</span>';
      } else if (totalTextVal !== undefined) {
        summaryCell.textContent = formatINR(totalTextVal);
      }
    }
    if (isSteel && active) {
      tr.querySelectorAll('[class*="steel-w-"]').forEach((el) => {
        el.textContent = '';
      });
    }
  }

  function buildRowActionsCell(deleteUrl, deleteFormClass, options) {
    const opts = options || {};
    const td = document.createElement('td');
    td.className = 'text-center row-actions-cell';

    const wrap = document.createElement('div');
    wrap.className = 'row-actions';

    if (opts.showHeaderToggle) {
      const chk = document.createElement('input');
      chk.type = 'checkbox';
      chk.setAttribute('data-field', 'is_header');
      chk.style.display = 'none';
      chk.checked = Boolean(opts.isHeader);

      const hBtn = document.createElement('button');
      hBtn.type = 'button';
      hBtn.className = 'btn btn-xs row-header-toggle-btn js-row-toggle-header' + (opts.isHeader ? ' is-active' : '');
      hBtn.title = 'Toggle header row';
      hBtn.setAttribute('aria-label', 'Toggle header row');
      hBtn.setAttribute('aria-pressed', opts.isHeader ? 'true' : 'false');
      hBtn.tabIndex = -1;
      hBtn.textContent = 'H';

      wrap.appendChild(chk);
      wrap.appendChild(hBtn);
    }

    const addBtn = document.createElement('button');
    addBtn.type = 'button';
    addBtn.className = 'btn btn-xs row-add-below-btn js-row-add-below';
    addBtn.title = 'Add row below';
    addBtn.setAttribute('aria-label', 'Add row below');
    addBtn.tabIndex = -1;
    addBtn.textContent = '+';

    const delForm = document.createElement('form');
    delForm.method = 'post';
    delForm.action = deleteUrl;
    delForm.style.margin = '0';
    delForm.className = deleteFormClass;

    const csrfInp = document.createElement('input');
    csrfInp.type = 'hidden';
    csrfInp.name = 'csrfmiddlewaretoken';
    csrfInp.value = getCsrfToken();

    const delBtn = document.createElement('button');
    delBtn.type = 'submit';
    delBtn.className = 'btn btn-danger btn-xs';
    delBtn.title = 'Delete row';
    delBtn.setAttribute('aria-label', 'Delete row');
    delBtn.tabIndex = -1;
    delBtn.textContent = '×';

    delForm.appendChild(csrfInp);
    delForm.appendChild(delBtn);
    wrap.appendChild(addBtn);
    wrap.appendChild(delForm);
    td.appendChild(wrap);
    return td;
  }

  function createCellInput(field, cls, value, type, placeholder) {
    const td = document.createElement('td');
    const inp = document.createElement('input');
    inp.className = cls;
    if (type) {
      inp.type = type;
      inp.step = 'any';
    }
    if (placeholder) inp.placeholder = placeholder;
    inp.setAttribute('data-field', field);
    inp.value = value ?? '';
    td.appendChild(inp);
    return td;
  }

  function buildAbstractRowElement(item) {
    const tr = document.createElement('tr');
    tr.className = 'abstract-row';
    tr.setAttribute('data-row-id', item.id);
    tr.setAttribute('data-update-url', item.update_url);

    tr.appendChild(createCellInput('serial_no', 'cell-input center', item.serial_no || ''));
    tr.appendChild(createCellInput('description', 'cell-input', item.description || ''));
    tr.appendChild(createCellInput('unit', 'cell-input center', item.unit || '', null, 'Sq.ft'));

    const srcTd = document.createElement('td');
    const tpl = document.getElementById('abstract-source-selects-template');
    if (tpl) {
      srcTd.appendChild(tpl.content.cloneNode(true));
      const srcSel = srcTd.querySelector('[data-field="source_type"]');
      const measSel = srcTd.querySelector('[data-field="measurement_section"]');
      const steelSel = srcTd.querySelector('[data-field="steel_section"]');
      if (srcSel) srcSel.value = item.source_type || 'MANUAL';
      if (measSel) measSel.value = item.measurement_section_id ? String(item.measurement_section_id) : '';
      if (steelSel) steelSel.value = item.steel_section_id ? String(item.steel_section_id) : '';
    }
    tr.appendChild(srcTd);

    const qtyTd = document.createElement('td');
    qtyTd.className = 'text-right num';
    const manualInp = document.createElement('input');
    manualInp.className = 'cell-input num';
    manualInp.type = 'number';
    manualInp.step = 'any';
    manualInp.setAttribute('data-field', 'manual_quantity');
    manualInp.value = item.manual_quantity || '0';
    const qtyDisp = document.createElement('span');
    qtyDisp.className = 'abs-qty-display fw-bold';
    qtyDisp.textContent = formatINR(item.quantity);
    qtyTd.appendChild(manualInp);
    qtyTd.appendChild(qtyDisp);
    tr.appendChild(qtyTd);

    tr.appendChild(createCellInput('rate', 'cell-input num', item.rate || '0', 'number'));

    const amtTd = document.createElement('td');
    amtTd.className = 'text-right num fw-bold abs-amount';
    amtTd.textContent = '₹ ' + formatINR(item.amount);
    tr.appendChild(amtTd);

    tr.appendChild(createCellInput('remark', 'cell-input', item.remark || ''));
    tr.appendChild(buildRowActionsCell(item.delete_url, 'js-abs-delete-form'));

    toggleAbstractSourceInputs(tr, item.source_type || 'MANUAL');
    return tr;
  }

  function buildMeasurementRowElement(row) {
    const tr = document.createElement('tr');
    const isHeader = Boolean(row.is_header);
    const qVal = parseFloat(row.quantity || '0');
    tr.className = 'measurement-row' + (isHeader ? ' is-header-row' : (qVal < 0 ? ' deduction-row' : ''));
    tr.setAttribute('data-row-id', row.id);
    tr.setAttribute('data-update-url', row.update_url);

    const fields = [
      { field: 'serial_no', cls: 'cell-input center', type: null, val: row.serial_no || '' },
      { field: 'particulars', cls: 'cell-input', type: null, val: row.particulars || '' },
      { field: 'nos_1', cls: 'cell-input num', type: 'number', val: row.nos_1 || '' },
      { field: 'nos_2', cls: 'cell-input num', type: 'number', val: row.nos_2 || '' },
      { field: 'length', cls: 'cell-input num', type: 'number', val: row.length || '' },
      { field: 'breadth', cls: 'cell-input num', type: 'number', val: row.breadth || '' },
      { field: 'height', cls: 'cell-input num', type: 'number', val: row.height || '' },
    ];

    fields.forEach((f) => {
      tr.appendChild(createCellInput(f.field, f.cls, f.val, f.type));
    });

    const qtyTd = document.createElement('td');
    qtyTd.className = 'text-right num fw-bold meas-qty';
    qtyTd.textContent = formatINR(row.quantity);
    tr.appendChild(qtyTd);

    tr.appendChild(createCellInput('remark', 'cell-input', row.remark || ''));
    tr.appendChild(buildRowActionsCell(row.delete_url, 'js-meas-delete-form', { showHeaderToggle: true, isHeader }));

    syncHeaderRowState(tr, isHeader, row.quantity);
    return tr;
  }

  function buildSteelRowElement(row, secCard) {
    const rawDias = (secCard && secCard.getAttribute('data-steel-diameters')) || '8,10,12,16,20,25,28,32';
    const diameters = rawDias.split(',').map((d) => d.trim()).filter(Boolean);
    const isHeader = Boolean(row.is_header);

    const tr = document.createElement('tr');
    tr.className = 'steel-row' + (isHeader ? ' is-header-row' : '');
    tr.setAttribute('data-row-id', row.id);
    tr.setAttribute('data-update-url', row.update_url);

    tr.appendChild(createCellInput('serial_no', 'cell-input center', row.serial_no || ''));
    tr.appendChild(createCellInput('description', 'cell-input', row.description || ''));

    const diaTd = document.createElement('td');
    const diaSel = document.createElement('select');
    diaSel.className = 'cell-select';
    diaSel.setAttribute('data-field', 'diameter');
    diameters.forEach((d) => {
      const opt = document.createElement('option');
      opt.value = d;
      opt.textContent = d;
      if (String(row.diameter) === d) opt.selected = true;
      diaSel.appendChild(opt);
    });
    diaTd.appendChild(diaSel);
    tr.appendChild(diaTd);

    tr.appendChild(createCellInput('calc_nos', 'cell-input center', row.calc_nos || ''));
    tr.appendChild(createCellInput('shape', 'cell-input center', row.shape || ''));
    tr.appendChild(createCellInput('no_of_bars', 'cell-input num', row.no_of_bars ?? '0', 'number'));
    tr.appendChild(createCellInput('cutting_length', 'cell-input num', row.cutting_length ?? '0', 'number'));

    const clTd = document.createElement('td');
    clTd.className = 'text-right num fw-bold steel-total-cl';
    clTd.textContent = formatINR(row.total_cutting_length);
    tr.appendChild(clTd);

    diameters.forEach((dia) => {
      const wTd = document.createElement('td');
      wTd.className = `text-right num steel-w-${dia}`;
      const w = !isHeader && row.weights && row.weights[dia];
      wTd.textContent = w ? formatINR(w) : '';
      tr.appendChild(wTd);
    });

    tr.appendChild(buildRowActionsCell(row.delete_url, 'js-steel-delete-form', { showHeaderToggle: true, isHeader }));
    syncHeaderRowState(tr, isHeader, row.total_cutting_length);
    return tr;
  }

  const SUPPLY_CATEGORIES = [
    { key: 'carpenter', label: 'Carpenter', inc: 'include_carpenter', totalKey: 'total_carpenter' },
    { key: 'mistri', label: 'Mistri', inc: 'include_mistri', totalKey: 'total_mistri' },
    { key: 'labour', label: 'Labour', inc: 'include_labour', totalKey: 'total_labour' },
    { key: 'supervisor', label: 'Supervisor', inc: 'include_supervisor', totalKey: 'total_supervisor' },
  ];

  function getSupplyCategoryStates(summary) {
    const states = {};
    SUPPLY_CATEGORIES.forEach((cat) => {
      if (summary && typeof summary[cat.inc] === 'boolean') {
        states[cat.key] = summary[cat.inc];
      } else {
        const cb = document.querySelector(`#supply-rates-bar .js-supply-cat-toggle[data-cat-key="${cat.key}"]`);
        states[cat.key] = cb ? cb.checked : true;
      }
    });
    return states;
  }

  function syncSupplyCategoryState(states, rootEl = document) {
    let activeCount = 0;
    SUPPLY_CATEGORIES.forEach((cat) => {
      const included = Boolean(states[cat.key]);
      if (included) activeCount += 1;
      rootEl.querySelectorAll(`[data-supply-cat="${cat.key}"]`).forEach((el) => {
        el.classList.toggle('supply-cat-hidden', !included);
      });
      if (rootEl === document) {
        const rateInput = document.querySelector(`#supply-rates-bar [data-cat-rate="${cat.key}"]`);
        if (rateInput) rateInput.disabled = !included;
        const absRow = document.querySelector(`[data-supply-abs-cat="${cat.key}"]`);
        if (absRow) absRow.classList.toggle('supply-cat-hidden', !included);
      }
    });
    if (rootEl === document) {
      let sno = 0;
      SUPPLY_CATEGORIES.forEach((cat) => {
        const absRow = document.querySelector(`[data-supply-abs-cat="${cat.key}"]`);
        if (!absRow) return;
        const snoEl = absRow.querySelector('.js-abs-sno');
        if (!absRow.classList.contains('supply-cat-hidden')) {
          sno += 1;
          if (snoEl) snoEl.textContent = String(sno);
        } else if (snoEl) {
          snoEl.textContent = '';
        }
      });
      const absEmpty = document.getElementById('sup-abs-empty-row');
      if (absEmpty) absEmpty.style.display = activeCount ? 'none' : '';
      document.querySelectorAll('.js-sup-pre-amt-col').forEach((td) => {
        td.colSpan = 6 + activeCount;
      });
      document.querySelectorAll('.js-sup-empty-col').forEach((td) => {
        td.colSpan = 8 + activeCount;
      });
    }
  }

  function updateSupplyBillTotals(res) {
    if (!res) return;
    const s = res.summary;
    if (s) {
      const catStates = getSupplyCategoryStates(s);
      syncSupplyCategoryState(catStates);
      const breakdownParts = SUPPLY_CATEGORIES
        .filter((cat) => catStates[cat.key])
        .map((cat) => `${cat.label}: ${s[cat.totalKey]}`);
      const textMap = {
        'sup-kpi-manpower': s.total_manpower,
        'sup-kpi-breakdown': breakdownParts.length ? breakdownParts.join(' • ') : 'No categories selected',
        'sup-kpi-subtotal': '₹ ' + formatINR(s.subtotal_amount),
        'sup-kpi-gst': '₹ ' + formatINR((parseFloat(s.sgst_amount) + parseFloat(s.cgst_amount)).toFixed(2)),
        'sup-kpi-grand': '₹ ' + formatINR(s.grand_total),
        'sup-tot-carpenter': s.total_carpenter,
        'sup-tot-mistri': s.total_mistri,
        'sup-tot-labour': s.total_labour,
        'sup-tot-supervisor': s.total_supervisor,
        'sup-subtotal': '₹ ' + formatINR(s.subtotal_amount),
        'sup-sgst': '₹ ' + formatINR(s.sgst_amount),
        'sup-cgst': '₹ ' + formatINR(s.cgst_amount),
        'sup-grand-total': '₹ ' + formatINR(s.grand_total),
        'sup-tds': '- ₹ ' + formatINR(s.tds_amount),
        'sup-net-payable': '₹ ' + formatINR(s.net_payable),
        'sup-abs-carpenter-qty': s.total_carpenter,
        'sup-abs-carpenter-rate': '₹ ' + formatINR(s.carpenter_rate),
        'sup-abs-carpenter-amt': '₹ ' + formatINR(s.carpenter_amount),
        'sup-abs-mistri-qty': s.total_mistri,
        'sup-abs-mistri-rate': '₹ ' + formatINR(s.mistri_rate),
        'sup-abs-mistri-amt': '₹ ' + formatINR(s.mistri_amount),
        'sup-abs-labour-qty': s.total_labour,
        'sup-abs-labour-rate': '₹ ' + formatINR(s.labour_rate),
        'sup-abs-labour-amt': '₹ ' + formatINR(s.labour_amount),
        'sup-abs-supervisor-qty': s.total_supervisor,
        'sup-abs-supervisor-rate': '₹ ' + formatINR(s.supervisor_rate),
        'sup-abs-supervisor-amt': '₹ ' + formatINR(s.supervisor_amount),
        'sup-abs-total-manpower': s.total_manpower,
        'sup-abs-subtotal': '₹ ' + formatINR(s.subtotal_amount),
        'sup-abs-sgst': '₹ ' + formatINR(s.sgst_amount),
        'sup-abs-cgst': '₹ ' + formatINR(s.cgst_amount),
        'sup-abs-grand': '₹ ' + formatINR(s.grand_total),
        'sup-abs-tds': '- ₹ ' + formatINR(s.tds_amount),
        'sup-abs-net': '₹ ' + formatINR(s.net_payable),
      };
      Object.entries(textMap).forEach(([id, val]) => {
        const el = document.getElementById(id);
        if (el) el.textContent = val;
      });

      ['sup-sgst-row', 'sup-cgst-row', 'sup-abs-sgst-row', 'sup-abs-cgst-row'].forEach((id) => {
        const row = document.getElementById(id);
        if (row) row.style.display = s.include_gst ? '' : 'none';
      });
      ['sup-tds-row', 'sup-net-row', 'sup-abs-tds-row', 'sup-abs-net-row'].forEach((id) => {
        const row = document.getElementById(id);
        if (row) row.style.display = s.apply_tds ? '' : 'none';
      });

      const grandSub = document.getElementById('sup-kpi-grand-sub');
      if (grandSub) {
        if (s.apply_tds) {
          grandSub.innerHTML = 'Less 1% TDS: -₹ ' + formatINR(s.tds_amount) + ' • Net: <strong>₹ ' + formatINR(s.net_payable) + '</strong>';
        } else {
          grandSub.textContent = 'No TDS cut';
        }
      }
    }
    if (res.item_amounts) {
      Object.entries(res.item_amounts).forEach(([rowId, amt]) => {
        const amtEl = document.querySelector(`tr.supply-row[data-row-id="${rowId}"] .supply-row-amount`);
        if (amtEl) amtEl.textContent = '₹ ' + formatINR(amt);
      });
    }
  }

  function buildSupplyRowElement(item) {
    const tr = document.createElement('tr');
    tr.className = 'supply-row';
    tr.setAttribute('data-row-id', item.id);
    tr.setAttribute('data-update-url', item.update_url);

    tr.appendChild(createCellInput('description', 'cell-input', item.description || '', null, 'e.g. Pre Aeration Tank'));
    tr.appendChild(createCellInput('work_date', 'cell-input center', item.work_date || '', 'date'));
    SUPPLY_CATEGORIES.forEach((cat) => {
      const td = createCellInput(cat.key, 'cell-input num', item[cat.key] ?? '0', 'number');
      td.setAttribute('data-supply-cat', cat.key);
      tr.appendChild(td);
    });
    tr.appendChild(createCellInput('work_details', 'cell-input', item.work_details || '', null, 'Work Details'));
    tr.appendChild(createCellInput('machines_used', 'cell-input', item.machines_used || '', null, 'Machines Used'));
    tr.appendChild(createCellInput('time_in', 'cell-input center', item.time_in || '', 'time'));
    tr.appendChild(createCellInput('time_out', 'cell-input center', item.time_out || '', 'time'));

    const amtTd = document.createElement('td');
    amtTd.className = 'text-right num fw-bold supply-row-amount';
    amtTd.textContent = '₹ ' + formatINR(item.amount || '0');
    tr.appendChild(amtTd);

    tr.appendChild(buildRowActionsCell(item.delete_url, 'js-supply-delete-form'));
    syncSupplyCategoryState(getSupplyCategoryStates(), tr);
    return tr;
  }

  const SHEET_CONFIGS = [
    {
      rowSelector: 'tr.abstract-row',
      cardSelector: '.abstract-sheet-card',
      tabEndSelector: null,
      getDefaultPayload: () => ({ description: '' }),
      buildRow: (res) => (res && res.item ? buildAbstractRowElement(res.item) : null),
      updateTotals: (card, res) => {
        updateSummaryKPIs(res.summary);
        updateAbstractTabBadge();
      },
    },
    {
      rowSelector: 'tr.measurement-row',
      cardSelector: '.measurement-section-card',
      tabEndSelector: 'tr.measurement-row [data-field="remark"]',
      getDefaultPayload: () => ({ nos_1: '1', nos_2: '1' }),
      buildRow: (res) => (res && res.row ? buildMeasurementRowElement(res.row) : null),
      updateTotals: updateMeasurementSectionTotals,
    },
    {
      rowSelector: 'tr.steel-row',
      cardSelector: '.steel-section-card',
      tabEndSelector: 'tr.steel-row:not(.is-header-row) [data-field="cutting_length"], tr.steel-row.is-header-row [data-field="description"]',
      getDefaultPayload: (tr) => {
        const diaEl = tr ? tr.querySelector('[data-field="diameter"]') : null;
        return { diameter: diaEl ? diaEl.value : '10' };
      },
      buildRow: (res, card) => (res && res.row ? buildSteelRowElement(res.row, card) : null),
      updateTotals: updateSteelSectionTotals,
    },
    {
      rowSelector: 'tr.supply-row',
      cardSelector: '.supply-sheet-card',
      tabEndSelector: 'tr.supply-row [data-field="time_out"]',
      getDefaultPayload: (tr) => {
        const dateInp = tr ? tr.querySelector('[data-field="work_date"]') : null;
        const addForm = document.querySelector('form.js-supply-add-form');
        const fallbackDate = addForm ? addForm.getAttribute('data-default-date') : '';
        return { work_date: (dateInp && dateInp.value) || fallbackDate || '' };
      },
      buildRow: (res) => (res && res.item ? buildSupplyRowElement(res.item) : null),
      updateTotals: (card, res) => updateSupplyBillTotals(res),
    },
  ];

  async function addSheetRow(config, card, payload, anchorTr, focusNewRow) {
    const addUrl = card ? card.getAttribute('data-add-row-url') : null;
    if (!addUrl || card.dataset.addingRow === '1') return null;
    card.dataset.addingRow = '1';
    try {
      const res = await postJson(addUrl, payload);
      const newTr = config.buildRow(res, card);
      if (newTr) {
        const tbody = card.querySelector('tbody');
        if (anchorTr && anchorTr.parentElement === tbody) {
          anchorTr.insertAdjacentElement('afterend', newTr);
        } else if (tbody) {
          const placeholder = tbody.querySelector('.empty-placeholder-row');
          if (placeholder) placeholder.remove();
          tbody.appendChild(newTr);
        }
      }
      config.updateTotals(card, res);
      flashSave('Row added ✓');
      if (newTr && focusNewRow) {
        const firstInput = newTr.querySelector('[data-field="serial_no"]') || newTr.querySelector('[data-field]');
        if (firstInput) {
          firstInput.focus();
          firstInput.scrollIntoView({ block: 'nearest' });
        }
      } else if (newTr) {
        newTr.scrollIntoView({ block: 'nearest' });
      }
      return newTr;
    } catch (err) {
      flashSave('Add failed!');
      return null;
    } finally {
      delete card.dataset.addingRow;
    }
  }

  // Toggle "H" header row option (Measurement & Sariya)
  document.addEventListener('click', async (e) => {
    const hBtn = e.target.closest('.js-row-toggle-header');
    if (!hBtn) return;
    const tr = hBtn.closest('tr[data-update-url]');
    if (!tr) return;
    const chk = tr.querySelector('[data-field="is_header"]');
    const nextState = chk ? !chk.checked : !tr.classList.contains('is-header-row');
    syncHeaderRowState(tr, nextState);
    await saveInlineRow(tr, false);
    if (typeof syncBillLocalBackup === 'function') syncBillLocalBackup();
  });

  // Allow adding a Sariya header row from the inline add bar without requiring bar counts
  document.addEventListener('change', (e) => {
    const toggle = e.target;
    if (!toggle.matches('.js-add-header-toggle')) return;
    const form = toggle.closest('form.js-steel-add-form');
    if (!form) return;
    ['no_of_bars', 'cutting_length'].forEach((name) => {
      const inp = form.querySelector(`input[name="${name}"]`);
      if (inp) inp.required = !toggle.checked;
    });
  });

  // Hover "+" button: insert a new row directly below the clicked row (Abstract, Measurement, Sariya)
  document.addEventListener('click', async (e) => {
    const addBtn = e.target.closest('.js-row-add-below');
    if (!addBtn) return;
    const tr = addBtn.closest('tr[data-row-id]');
    if (!tr) return;
    const config = SHEET_CONFIGS.find((c) => tr.matches(c.rowSelector));
    if (!config) return;
    const card = tr.closest(config.cardSelector);
    if (!card) return;

    const payload = {
      ...config.getDefaultPayload(tr),
      after_id: tr.getAttribute('data-row-id'),
    };
    await addSheetRow(config, card, payload, tr, true);
  });

  // Supply Bill manpower shift rates & GST/TDS auto-save
  document.addEventListener('change', async (e) => {
    const input = e.target;
    if (!input.matches('.js-supply-rate-field')) return;
    const bar = document.getElementById('supply-rates-bar');
    if (!bar) return;
    const url = bar.getAttribute('data-update-url');
    if (!url) return;
    const payload = {};
    bar.querySelectorAll('.js-supply-rate-field').forEach((el) => {
      const f = el.getAttribute('data-rate-field');
      payload[f] = el.type === 'checkbox' ? el.checked : el.value;
    });
    try {
      const res = await postJson(url, payload);
      updateSupplyBillTotals(res);
      flashSave('Rates saved ✓');
    } catch (err) {
      flashSave('Save failed!');
    }
  });

  // AJAX Add / Delete row in Measurement, Sariya, and Supply sections (plus Abstract AJAX delete)
  document.addEventListener('submit', async (e) => {
    const form = e.target;
    if (form.matches('.js-meas-add-form, .js-steel-add-form, .js-supply-add-form')) {
      e.preventDefault();
      const isSteel = form.matches('.js-steel-add-form');
      const isSupply = form.matches('.js-supply-add-form');
      const rowSel = isSupply ? 'tr.supply-row' : (isSteel ? 'tr.steel-row' : 'tr.measurement-row');
      const config = SHEET_CONFIGS.find((c) => c.rowSelector === rowSel);
      const secCard = form.closest(config.cardSelector);
      if (!secCard) return;
      const payload = {};
      form.querySelectorAll('input[name], select[name]').forEach((el) => {
        if (el.name !== 'csrfmiddlewaretoken') {
          payload[el.name] = el.type === 'checkbox' ? el.checked : el.value;
        }
      });
      const newTr = await addSheetRow(config, secCard, payload, null, false);
      if (newTr) {
        const defaultDate = form.getAttribute('data-default-date') || '';
        form.querySelectorAll('input[name]').forEach((inp) => {
          if (inp.name === 'csrfmiddlewaretoken') return;
          if (inp.type === 'checkbox') {
            inp.checked = false;
          } else if (inp.name === 'nos_1' || inp.name === 'nos_2') {
            inp.value = '1';
          } else if (inp.name === 'work_date') {
            inp.value = defaultDate;
          } else {
            inp.value = '';
          }
        });
        if (isSteel) {
          ['no_of_bars', 'cutting_length'].forEach((name) => {
            const inp = form.querySelector(`input[name="${name}"]`);
            if (inp) inp.required = true;
          });
        }
      }
      return;
    }

    if (form.matches('.js-meas-delete-form, .js-steel-delete-form, .js-abs-delete-form, .js-supply-delete-form')) {
      e.preventDefault();
      if (form.matches('.js-abs-delete-form') && !confirm('Remove this item?')) {
        return;
      }
      const tr = form.closest('tr');
      const config = tr ? SHEET_CONFIGS.find((c) => tr.matches(c.rowSelector)) : null;
      const card = config ? tr.closest(config.cardSelector) : null;
      if (!tr || !config || !card) return;
      try {
        const res = await postJson(form.action, {});
        tr.remove();
        config.updateTotals(card, res);
        flashSave('Row deleted ✓');
      } catch (err) {
        flashSave('Delete failed!');
      }
    }
  });

  // Press Tab at the end of the last row in Measurement or Sariya section to auto-add next row
  document.addEventListener('keydown', async (e) => {
    if (e.key !== 'Tab' || e.shiftKey || e.ctrlKey || e.metaKey || e.altKey) return;
    const input = e.target;
    const config = SHEET_CONFIGS.find((c) => c.tabEndSelector && input.matches(c.tabEndSelector));
    if (!config) return;
    const tr = input.closest(config.rowSelector);
    const tbody = tr ? tr.parentElement : null;
    const secCard = tr ? tr.closest(config.cardSelector) : null;
    if (!tr || !tbody || !secCard) return;

    const rows = tbody.querySelectorAll(config.rowSelector);
    if (rows.length === 0 || rows[rows.length - 1] !== tr) return;

    const addUrl = secCard.getAttribute('data-add-row-url');
    if (!addUrl) return;

    e.preventDefault();
    await addSheetRow(config, secCard, config.getDefaultPayload(tr), null, true);
  });

  // Periodic Auto-Save (every 2 minutes) + Local Browser Backup for Bill Workspace
  const workspace = document.getElementById('bill-workspace');
  let syncBillLocalBackup = null;

  if (workspace) {
    const billId = workspace.getAttribute('data-bill-id');
    const activeTab = workspace.getAttribute('data-active-tab') || 'abstract';
    const backupKey = `mallick_bill_backup_${billId}_${activeTab}`;
    const AUTOSAVE_INTERVAL_MS = 120000; // 2 minutes
    const statusEl = document.getElementById('autosave-status');
    const saveNowBtn = document.getElementById('btn-save-now');
    const restoreBanner = document.getElementById('autosave-restore-banner');
    const restoreText = document.getElementById('autosave-restore-text');
    const restoreBtn = document.getElementById('autosave-restore-btn');
    const dismissBtn = document.getElementById('autosave-dismiss-btn');

    function formatClock(ts) {
      return new Date(ts).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    }

    function collectAddBarDrafts() {
      const drafts = [];
      document.querySelectorAll('form.inline-add-bar').forEach((form) => {
        const action = form.getAttribute('action');
        if (!action) return;
        const fields = {};
        let hasTyped = false;
        form.querySelectorAll('input[name], select[name]').forEach((el) => {
          if (el.name === 'csrfmiddlewaretoken') return;
          if (el.type === 'checkbox') {
            fields[el.name] = el.checked;
            if (el.checked) hasTyped = true;
            return;
          }
          fields[el.name] = el.value;
          const isDefaultNos = (el.name === 'nos_1' || el.name === 'nos_2') && el.value === '1';
          if (el.tagName === 'INPUT' && el.value.trim() !== '' && !isDefaultNos) {
            hasTyped = true;
          }
        });
        if (hasTyped) {
          drafts.push({ action, fields });
        }
      });
      return drafts;
    }

    syncBillLocalBackup = function () {
      try {
        const dirtyRows = [];
        document.querySelectorAll('tr[data-update-url][data-dirty="1"]').forEach((tr) => {
          dirtyRows.push({
            url: tr.getAttribute('data-update-url'),
            fields: collectRowPayload(tr),
          });
        });
        const addBars = collectAddBarDrafts();
        const hasPendingChanges = dirtyRows.length > 0 || addBars.length > 0;
        const now = Date.now();
        localStorage.setItem(
          backupKey,
          JSON.stringify({
            savedAt: now,
            hasPendingChanges,
            dirtyRows,
            addBars,
          })
        );
        return now;
      } catch (e) {
        return Date.now();
      }
    };

    document.addEventListener('input', (e) => {
      const tr = e.target.closest('tr[data-update-url]');
      if (tr && e.target.matches('[data-field]')) {
        tr.dataset.dirty = '1';
      }
      if (tr || e.target.closest('form.inline-add-bar')) {
        syncBillLocalBackup();
      }
    });

    async function runAutoSaveBackup(manual) {
      const dirtyTrs = Array.from(document.querySelectorAll('tr[data-update-url][data-dirty="1"]'));
      let allOk = true;
      for (const tr of dirtyTrs) {
        const ok = await saveInlineRow(tr, !manual);
        if (!ok) allOk = false;
      }
      const ts = syncBillLocalBackup();
      if (statusEl) {
        statusEl.textContent = (allOk ? 'Auto-saved • ' : 'Backup local only • ') + formatClock(ts);
      }
      if (manual) {
        flashSave(allOk ? 'Backup saved ✓' : 'Saved to browser backup');
      }
    }

    setInterval(() => {
      runAutoSaveBackup(false);
    }, AUTOSAVE_INTERVAL_MS);

    if (saveNowBtn) {
      saveNowBtn.addEventListener('click', () => runAutoSaveBackup(true));
    }

    window.addEventListener('beforeunload', () => {
      syncBillLocalBackup();
      const dirtyTrs = document.querySelectorAll('tr[data-update-url][data-dirty="1"]');
      dirtyTrs.forEach((tr) => {
        const url = tr.getAttribute('data-update-url');
        if (!url) return;
        try {
          fetch(url, {
            method: 'POST',
            keepalive: true,
            headers: {
              'Content-Type': 'application/json',
              'X-CSRFToken': getCsrfToken(),
              'X-Requested-With': 'XMLHttpRequest',
              'Accept': 'application/json',
            },
            body: JSON.stringify(collectRowPayload(tr)),
          });
        } catch (e) {}
      });
    });

    // Check for unsaved local backup from a previous crash/disconnect
    try {
      const raw = localStorage.getItem(backupKey);
      if (raw) {
        const backup = JSON.parse(raw);
        if (backup && backup.hasPendingChanges && ((backup.dirtyRows || []).length > 0 || (backup.addBars || []).length > 0)) {
          if (restoreText) {
            restoreText.textContent = 'Unsaved backup found from ' + formatClock(backup.savedAt || Date.now()) + '.';
          }
          if (restoreBanner) restoreBanner.style.display = 'flex';
          if (restoreBtn) {
            restoreBtn.addEventListener('click', async () => {
              for (const rowSnap of backup.dirtyRows || []) {
                const tr = document.querySelector(`tr[data-update-url="${rowSnap.url}"]`);
                if (!tr) continue;
                Object.entries(rowSnap.fields || {}).forEach(([field, val]) => {
                  const el = tr.querySelector(`[data-field="${field}"]`);
                  if (!el) return;
                  if (el.type === 'checkbox') el.checked = Boolean(val);
                  else el.value = val;
                  if (field === 'is_header') syncHeaderRowState(tr, Boolean(val));
                });
                tr.dataset.dirty = '1';
                await saveInlineRow(tr, true);
              }
              (backup.addBars || []).forEach((barSnap) => {
                const form = document.querySelector(`form.inline-add-bar[action="${barSnap.action}"]`);
                if (!form) return;
                Object.entries(barSnap.fields || {}).forEach(([name, val]) => {
                  const el = form.elements.namedItem(name);
                  if (!el) return;
                  if (el.type === 'checkbox') el.checked = Boolean(val);
                  else el.value = val;
                });
              });
              syncBillLocalBackup();
              if (restoreBanner) restoreBanner.style.display = 'none';
              flashSave('Backup restored ✓');
            });
          }
          if (dismissBtn) {
            dismissBtn.addEventListener('click', () => {
              localStorage.removeItem(backupKey);
              if (restoreBanner) restoreBanner.style.display = 'none';
            });
          }
        }
      }
    } catch (e) {}
  }
})();
