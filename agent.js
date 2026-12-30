(function (global) {
  'use strict';
  const E = global.BillToEngine;
  const examples = {
    invoice_id: ['invoice reference', 'invoice identifier', 'رقم الفاتورة'],
    po: ['order reference', 'purchase order ref', 'رقم أمر الشراء'],
    buyer_ref: ['contract customer', 'contractual buyer', 'مرجع المشتري'],
    vat_trn: ['tax registration id', 'الرقم الضريبي'],
    peppol_id: ['electronic address', 'peppol endpoint', 'عنوان بيبول']
  };

  function grams(value) {
    const s = ' ' + String(value).trim().toLowerCase().replace(/[_ -]+/g, ' ') + ' ';
    const out = new Set();
    for (let i = 0; i + 2 < s.length; i++) out.add(s.slice(i, i + 3));
    return out;
  }

  // Sørensen–Dice similarity. Scores rank candidates, not probabilities.
  function score(a, b) {
    let common = 0;
    for (const token of b) if (a.has(token)) common++;
    return 2 * common / (a.size + b.size);
  }

  function propose(tables, mapping, analysis) {
    const notes = [];
    const columns = tables.Invoices.headers.map(grams);
    const assigned = new Set(Object.values(mapping.Invoices));
    for (const [role, labels] of Object.entries(examples)) {
      if (mapping.Invoices[role] != null || analysis.ambiguities.some(a => a.sheet === 'Invoices' && a.role === role)) continue;
      const refs = labels.map(grams);
      const ranked = columns.map((col, i) => ({i, value: Math.max(...refs.map(ref => score(col, ref)))}))
        .sort((a, b) => b.value - a.value);
      const top = ranked[0];
      if (!top || top.value < 0.72 || assigned.has(top.i) || (ranked[1] && top.value - ranked[1].value < 0.15)) continue;
      // Never infer an independent buyer or order from a qualified label
      // such as "former contractual buyer" or "shipping order reference".
      if ((role === 'buyer_ref' || role === 'po') && top.value !== 1) continue;
      mapping.Invoices[role] = top.i;
      assigned.add(top.i);
      notes.push(E.colLetter(top.i) + ' → ' + E.ROLE_LABELS[role]);
    }
    return notes;
  }

  // Independently compare references against unique orders. Never infer a
  // contract from this comparison: the order itself can be wrong.
  function inspect(tables, mapping, candidates) {
    const inv = mapping.Invoices, ord = mapping.Orders;
    if ([inv.po, ord.po, ord.bill_to].some(x => x == null)) return '';
    const read = (row, i) => String(row[i] ?? '').trim();
    const orders = new Map();
    for (const row of tables.Orders.rows) {
      const key = read(row, ord.po);
      if (key) orders.set(key, orders.has(key) ? '' : read(row, ord.bill_to));
    }
    const pairs = tables.Invoices.rows.map(row => [row, orders.get(read(row, inv.po))]).filter(pair => pair[1]);
    if (!pairs.length) return 'No unique order with a bill-to entity is available for comparison.';
    return 'Agreement with the bill-to on unique orders: ' + candidates.map(i =>
      E.colLetter(i) + ' ' + pairs.filter(([row, id]) => read(row, i) === id).length + '/' + pairs.length
    ).join(', ') + '. Order agreement alone cannot establish the contractual buyer.';
  }

  function challenge() {
    const tables = E.sampleTables();
    tables.Invoices.headers = ['Invoice reference', 'Order reference', 'Customer', 'Tax registration number', 'Electronic address', 'Customer'];
    tables.Invoices.rows.forEach((row, i) => row.push(['E-1', 'E-1', 'E-2', 'E-1'][i]));
    return tables;
  }

  function checklist(run) {
    return ['BillTo Check | ' + run.id + ' | ' + run.batchDate, 'Resolve these holds at source, then run a new check.',
      ...run.results.filter(r => r.decision === 'HOLD').map(r =>
        [r.origin.invoiceRef + ' | ' + (r.invoice || '(missing ID)') + ' | PO ' + (r.po || '(missing)'),
          r.code + ' — ' + r.reason, '[ ] ' + r.requiredAction].join('\n'))].join('\n\n');
  }
  global.BillToAgent = { propose, inspect, challenge, checklist };
})(window);
