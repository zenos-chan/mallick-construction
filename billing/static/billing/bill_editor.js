(function () {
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

    const url = tr.getAttribute('data-update-url');
    const payload = collectRowPayload(tr);

    try {
      const res = await postJson(url, payload);
      flashSave('Saved ✓');
      updateSummaryKPIs(res.summary);

      // Update Abstract row values
      if (tr.classList.contains('abstract-row') && res.item) {
        const qtyDisplay = tr.querySelector('.abs-qty-display');
        const manualInput = tr.querySelector('[data-field="manual_quantity"]');
        if (qtyDisplay) qtyDisplay.textContent = formatINR(res.item.quantity);
        if (manualInput && tr.querySelector('[data-field="source_type"]').value === 'MANUAL') {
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

      // Update Site Quotation row & totals
      if (tr.classList.contains('quotation-row') && res.item) {
        const rateInput = tr.querySelector('[data-field="rate"]');
        if (rateInput && res.item.rate !== undefined) {
          rateInput.value = parseFloat(res.item.rate);
        }
        const amtEl = tr.querySelector('.qtn-amount');
        if (amtEl) amtEl.textContent = '₹ ' + formatINR(res.item.amount);
        updateQuotationSummary(res.summary);
      }
    } catch (err) {
      flashSave('Save failed!');
    }
  });

  function updateQuotationSummary(summary) {
    if (!summary) return;
    const gstTotal = (parseFloat(summary.sgst_amount || '0') + parseFloat(summary.cgst_amount || '0')).toFixed(2);
    const map = {
      'qtn-kpi-subtotal': '₹ ' + formatINR(summary.subtotal_amount),
      'qtn-kpi-gst': '₹ ' + formatINR(gstTotal),
      'qtn-kpi-grand-total': '₹ ' + formatINR(summary.grand_total),
      'qtn-subtotal': '₹ ' + formatINR(summary.subtotal_amount),
      'qtn-gst-total': '₹ ' + formatINR(gstTotal),
      'qtn-sgst': formatINR(summary.sgst_amount),
      'qtn-cgst': formatINR(summary.cgst_amount),
      'qtn-grand-total': '₹ ' + formatINR(summary.grand_total),
    };
    Object.entries(map).forEach(([id, val]) => {
      const el = document.getElementById(id);
      if (el) el.textContent = val;
    });
  }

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

  document.addEventListener('change', async (e) => {
    const gstToggle = e.target;
    if (!gstToggle.matches('#toggle-include-gst')) return;
    const url = gstToggle.getAttribute('data-url');
    try {
      const res = await postJson(url, { include_gst_in_total: gstToggle.checked });
      flashSave('Saved ✓');
      updateQuotationSummary(res.summary);
    } catch (err) {
      gstToggle.checked = !gstToggle.checked;
      flashSave('Save failed!');
    }
  });
})();
