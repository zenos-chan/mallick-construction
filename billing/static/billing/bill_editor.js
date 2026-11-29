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
      const qEl = tr.querySelector('.meas-qty');
      const qVal = parseFloat(res.row.quantity || '0');
      if (qEl) qEl.textContent = formatINR(res.row.quantity);
      tr.classList.toggle('deduction-row', qVal < 0);
      const secCard = tr.closest('.measurement-section-card');
      if (secCard && res.section_total !== undefined) {
        const stEl = secCard.querySelector('.meas-section-total');
        if (stEl) stEl.textContent = formatINR(res.section_total);
      }
    }

    // Update Sariya row & totals
    if (tr.classList.contains('steel-row') && res.row) {
      const clEl = tr.querySelector('.steel-total-cl');
      if (clEl) clEl.textContent = formatINR(res.row.total_cutting_length);
      Object.entries(res.row.weights || {}).forEach(([dia, w]) => {
        const wEl = tr.querySelector(`.steel-w-${dia}`);
        if (wEl) wEl.textContent = w ? formatINR(w) : '';
      });
      const secCard = tr.closest('.steel-section-card');
      if (secCard) {
        Object.entries(res.section_weights || {}).forEach(([dia, w]) => {
          const el = secCard.querySelector(`.sec-w-${dia}`);
          if (el) el.textContent = formatINR(w);
        });
        const totEl = secCard.querySelector('.sec-total-weight');
        if (totEl) totEl.textContent = formatINR(res.section_total) + ' kg';
      }
      Object.entries(res.bill_weights || {}).forEach(([dia, w]) => {
        const el = document.getElementById(`bill-w-${dia}`);
        if (el) el.textContent = formatINR(w);
      });
    }

    // Update Site Quotation row rate
    if (tr.classList.contains('quotation-row') && res.item) {
      const rateInput = tr.querySelector('[data-field="rate"]');
      if (rateInput && document.activeElement !== rateInput && res.item.rate !== undefined) {
        rateInput.value = parseFloat(res.item.rate);
      }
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

  function buildMeasurementRowElement(row) {
    const tr = document.createElement('tr');
    const qVal = parseFloat(row.quantity || '0');
    tr.className = 'measurement-row' + (qVal < 0 ? ' deduction-row' : '');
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
      const td = document.createElement('td');
      const inp = document.createElement('input');
      inp.className = f.cls;
      if (f.type) {
        inp.type = f.type;
        inp.step = 'any';
      }
      inp.setAttribute('data-field', f.field);
      inp.value = f.val;
      td.appendChild(inp);
      tr.appendChild(td);
    });

    const qtyTd = document.createElement('td');
    qtyTd.className = 'text-right num fw-bold meas-qty';
    qtyTd.textContent = formatINR(row.quantity);
    tr.appendChild(qtyTd);

    const remTd = document.createElement('td');
    const remInp = document.createElement('input');
    remInp.className = 'cell-input';
    remInp.setAttribute('data-field', 'remark');
    remInp.value = row.remark || '';
    remTd.appendChild(remInp);
    tr.appendChild(remTd);

    const delTd = document.createElement('td');
    delTd.className = 'text-center';
    const delForm = document.createElement('form');
    delForm.method = 'post';
    delForm.action = row.delete_url;
    delForm.style.margin = '0';
    delForm.className = 'js-meas-delete-form';
    const csrfInp = document.createElement('input');
    csrfInp.type = 'hidden';
    csrfInp.name = 'csrfmiddlewaretoken';
    csrfInp.value = getCsrfToken();
    const delBtn = document.createElement('button');
    delBtn.type = 'submit';
    delBtn.className = 'btn btn-danger btn-xs';
    delBtn.tabIndex = -1;
    delBtn.textContent = '×';
    delForm.appendChild(csrfInp);
    delForm.appendChild(delBtn);
    delTd.appendChild(delForm);
    tr.appendChild(delTd);

    return tr;
  }

  function appendMeasurementRow(secCard, res) {
    if (!res || !res.row) return null;
    const tbody = secCard.querySelector('tbody');
    if (!tbody) return null;
    const newTr = buildMeasurementRowElement(res.row);
    tbody.appendChild(newTr);
    updateMeasurementSectionTotals(secCard, res);
    return newTr;
  }

  // AJAX Add / Delete row in Measurement sections (no page reload or scroll jump)
  document.addEventListener('submit', async (e) => {
    const form = e.target;
    if (form.matches('.js-meas-add-form')) {
      e.preventDefault();
      const secCard = form.closest('.measurement-section-card');
      if (!secCard || secCard.dataset.addingRow === '1') return;
      secCard.dataset.addingRow = '1';
      const payload = {};
      form.querySelectorAll('input[name]').forEach((inp) => {
        if (inp.name !== 'csrfmiddlewaretoken') {
          payload[inp.name] = inp.value;
        }
      });
      try {
        const res = await postJson(form.action, payload);
        const newTr = appendMeasurementRow(secCard, res);
        flashSave('Row added ✓');
        form.querySelectorAll('input[name]').forEach((inp) => {
          if (inp.name === 'csrfmiddlewaretoken') return;
          if (inp.name === 'nos_1' || inp.name === 'nos_2') {
            inp.value = '1';
          } else {
            inp.value = '';
          }
        });
        if (newTr) newTr.scrollIntoView({ block: 'nearest' });
      } catch (err) {
        flashSave('Add failed!');
      } finally {
        delete secCard.dataset.addingRow;
      }
      return;
    }

    if (form.matches('.js-meas-delete-form')) {
      e.preventDefault();
      const tr = form.closest('tr.measurement-row');
      const secCard = form.closest('.measurement-section-card');
      if (!tr || !secCard) return;
      try {
        const res = await postJson(form.action, {});
        tr.remove();
        updateMeasurementSectionTotals(secCard, res);
        flashSave('Row deleted ✓');
      } catch (err) {
        flashSave('Delete failed!');
      }
    }
  });

  // Press Tab at the end (Remark) of the last row in a Measurement section to auto-add next row
  document.addEventListener('keydown', async (e) => {
    if (e.key !== 'Tab' || e.shiftKey || e.ctrlKey || e.metaKey || e.altKey) return;
    const input = e.target;
    if (!input.matches('tr.measurement-row [data-field="remark"]')) return;
    const tr = input.closest('tr.measurement-row');
    const tbody = tr ? tr.parentElement : null;
    const secCard = tr ? tr.closest('.measurement-section-card') : null;
    if (!tr || !tbody || !secCard) return;

    const rows = tbody.querySelectorAll('tr.measurement-row');
    if (rows.length === 0 || rows[rows.length - 1] !== tr) return;

    const addUrl = secCard.getAttribute('data-add-row-url');
    if (!addUrl) return;

    e.preventDefault();
    if (secCard.dataset.addingRow === '1') return;
    secCard.dataset.addingRow = '1';

    try {
      const res = await postJson(addUrl, { nos_1: '1', nos_2: '1' });
      const newTr = appendMeasurementRow(secCard, res);
      flashSave('Row added ✓');
      if (newTr) {
        const firstInput = newTr.querySelector('[data-field="serial_no"]');
        if (firstInput) {
          firstInput.focus();
          firstInput.scrollIntoView({ block: 'nearest' });
        }
      }
    } catch (err) {
      flashSave('Add failed!');
    } finally {
      delete secCard.dataset.addingRow;
    }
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
                });
                tr.dataset.dirty = '1';
                await saveInlineRow(tr, true);
              }
              (backup.addBars || []).forEach((barSnap) => {
                const form = document.querySelector(`form.inline-add-bar[action="${barSnap.action}"]`);
                if (!form) return;
                Object.entries(barSnap.fields || {}).forEach(([name, val]) => {
                  const el = form.elements.namedItem(name);
                  if (el) el.value = val;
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
