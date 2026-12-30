/* BillTo Check — deterministic verification engine.
 * Pure functions, no network. Used by the browser UI and by the test harness.
 * Rules version is recorded in every exported workbook.
 */
(function (global) {
  'use strict';

  const RULES_VERSION = 'billto-rules-1.1';
  const SCHEME = '0235';
  const SCHEME_RE = /^0235:\d{10}$/;

  const CANONICAL_HEADERS = {
    Invoices: { invoice_id: 'Invoice', po: 'PO', buyer_ref: 'BuyerRef', vat_trn: 'VAT_TRN', peppol_id: 'Peppol_ID' },
    Orders: { po: 'PO', bill_to: 'Bill_to_ID', ship_to: 'Ship_to_ID' },
    Buyers: {
      entity_id: 'Entity_ID', legal_name: 'Legal_name', vat_trn: 'VAT_TRN',
      peppol_id: 'Confirmed_Peppol_ID', scheme: 'Scheme',
      valid_from: 'Valid_from', valid_until: 'Valid_until'
    }
  };

  const REQUIRED_ROLES = {
    Invoices: ['invoice_id', 'po', 'buyer_ref', 'vat_trn', 'peppol_id'],
    Orders: ['po', 'bill_to', 'ship_to'],
    Buyers: ['entity_id', 'legal_name', 'vat_trn', 'peppol_id', 'scheme', 'valid_from', 'valid_until']
  };

  const ROLE_LABELS = {
    invoice_id: 'Invoice number', po: 'Purchase order', buyer_ref: 'Buyer reference (contract)', vat_trn: 'VAT TRN',
    peppol_id: 'Peppol address', entity_id: 'Entity ID', legal_name: 'Legal name', scheme: 'Address scheme',
    valid_from: 'Valid from', valid_until: 'Valid until', bill_to: 'Bill-to entity', ship_to: 'Ship-to entity'
  };

  const ALIASES = {
    Invoices: {
      invoice_id: ['invoice', 'invoice id', 'invoice no', 'invoice number', 'invoice #', 'номер счета', 'счет', 'счёт', 'инвойс'],
      po: ['po', 'po number', 'po no', 'purchase order', 'purchase order number', 'order', 'order id', 'order number', 'номер заказа', 'заказ', 'заказ №'],
      buyer_ref: ['buyerref', 'buyer ref', 'buyer reference', 'buyer ref contract', 'contract buyer', 'contract ref', 'buyer code', 'договор', 'покупатель по договору', 'код покупателя'],
      vat_trn: ['vat trn', 'vat', 'vat number', 'vat no', 'trn', 'tax registration number', 'ндс', 'инн'],
      peppol_id: ['peppol_id', 'peppol id', 'peppol', 'peppol address', 'address', 'адрес peppol', 'peppol адрес', 'адрес']
    },
    Orders: {
      po: ['po', 'po number', 'po no', 'purchase order', 'purchase order number', 'order', 'order id', 'order number', 'номер заказа', 'заказ', 'заказ №'],
      bill_to: ['bill_to_id', 'bill to id', 'bill to', 'bill-to', 'billto', 'bill to entity', 'bill-to entity', 'получатель счета', 'плательщик'],
      ship_to: ['ship_to_id', 'ship to id', 'ship to', 'ship-to', 'shipto', 'ship to entity', 'ship-to entity', 'грузополучатель', 'доставка']
    },
    Buyers: {
      entity_id: ['entity_id', 'entity id', 'buyer id', 'entity', 'id', 'код юрлица', 'код'],
      legal_name: ['legal_name', 'legal name', 'name', 'company', 'legal entity', 'название', 'наименование', 'юрлицо'],
      vat_trn: ['vat trn', 'vat', 'vat number', 'vat no', 'trn', 'tax registration number', 'ндс', 'инн'],
      peppol_id: ['peppol_id', 'peppol id', 'peppol', 'peppol address', 'address', 'confirmed peppol id', 'confirmed peppol address', 'адрес peppol', 'peppol адрес', 'подтвержденный адрес', 'адрес'],
      scheme: ['scheme', 'address scheme', 'peppol scheme', 'схема', 'схема адреса'],
      valid_from: ['valid_from', 'valid from', 'from', 'действует с', 'дата начала'],
      valid_until: ['valid_until', 'valid until', 'valid to', 'until', 'to', 'действует до', 'дата окончания']
    }
  };

  function norm(s) {
    return String(s == null ? '' : s).trim().toLowerCase().replace(/[\s_\-]+/g, ' ').replace(/[.:;]+$/g, '').trim();
  }

  function colLetter(i) {
    let s = '';
    i = i + 1;
    while (i > 0) {
      const m = (i - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      i = Math.floor((i - 1) / 26);
    }
    return s;
  }

  function cellRef(colIndex, dataRowIndex) {
    return colLetter(colIndex) + (dataRowIndex + 2);
  }

  function sampleTables() {
    return {
      Invoices: {
        headers: ['Invoice', 'PO', 'BuyerRef', 'VAT_TRN', 'Peppol_ID'],
        rows: [
          ['I-101', 'P-41', 'E-1', '100900000000003', '0235:1000000101'],
          ['I-102', 'P-42', 'E-2', '100900000000003', '0235:1000000101'],
          ['I-103', 'P-43', 'E-2', '100900000000003', ''],
          ['I-104', 'P-44', 'E-1', '100900000000003', '0235:1000000101']
        ]
      },
      Orders: {
        headers: ['PO', 'Bill_to_ID', 'Ship_to_ID'],
        rows: [
          ['P-41', 'E-1', 'E-1'],
          ['P-42', 'E-2', 'E-1'],
          ['P-43', 'E-2', 'E-2']
        ]
      },
      Buyers: {
        headers: ['Entity_ID', 'Legal_name', 'VAT_TRN', 'Confirmed_Peppol_ID', 'Scheme', 'Valid_from', 'Valid_until'],
        rows: [
          ['E-1', 'Sample North LLC', '100900000000003', '0235:1000000101', '0235', '2026-01-01', '2030-12-31'],
          ['E-2', 'Sample South LLC', '100900000000003', '0235:1000000202', '0235', '2026-01-01', '2030-12-31']
        ]
      }
    };
  }

  /* ---------- Schema analysis ---------- */

  function aliasCandidates(sheet, role, headers) {
    const al = ALIASES[sheet][role];
    const out = [];
    headers.forEach(function (h, idx) {
      if (al.indexOf(norm(h)) !== -1) out.push(idx);
    });
    return out;
  }

  function analyzeSchema(tables) {
    const result = {
      status: 'needs_ai',
      mapping: {},
      ambiguities: [],
      duplicates: [],
      missingSheets: [],
      extras: {},
      notes: []
    };
    const sheets = ['Invoices', 'Orders', 'Buyers'];
    let canonical = true;
    let allMatched = true;

    sheets.forEach(function (sheet) {
      if (!tables || !tables[sheet]) {
        result.missingSheets.push(sheet);
        allMatched = false;
        canonical = false;
        return;
      }
      const headers = tables[sheet].headers || [];
      result.mapping[sheet] = {};

      // Duplicate normalized header names are ambiguous by definition.
      const seen = Object.create(null);
      headers.forEach(function (h, idx) {
        const n = norm(h);
        if (!n) return;
        if (seen[n] == null) seen[n] = [];
        seen[n].push(idx);
      });
      Object.keys(seen).forEach(function (n) {
        if (seen[n].length > 1) {
          result.duplicates.push({ sheet: sheet, header: headers[seen[n][0]], columns: seen[n].map(function (i) { return colLetter(i); }) });
        }
      });

      const usedColumns = {};
      let sheetMatched = true;
      REQUIRED_ROLES[sheet].forEach(function (role) {
        const cand = aliasCandidates(sheet, role, headers);
        if (cand.length === 1 && usedColumns[cand[0]] == null) {
          result.mapping[sheet][role] = cand[0];
          usedColumns[cand[0]] = role;
          if (norm(headers[cand[0]]) !== norm(CANONICAL_HEADERS[sheet][role])) canonical = false;
        } else {
          sheetMatched = false;
          canonical = false;
          if (cand.length > 1) {
            result.ambiguities.push({
              sheet: sheet, role: role,
              columns: cand.map(function (i) { return colLetter(i) + ' "' + headers[i] + '"'; })
            });
          }
        }
      });

      // Extra columns stop automatic acceptance; they need a human look.
      headers.forEach(function (h, idx) {
        if (norm(h) && usedColumns[idx] == null) {
          canonical = false;
          if (!result.extras[sheet]) result.extras[sheet] = [];
          result.extras[sheet].push(colLetter(idx) + ' "' + h + '"');
        }
      });
      if (!sheetMatched) allMatched = false;
    });

    if (result.missingSheets.length) {
      result.status = 'missing';
      return result;
    }
    if (canonical && result.duplicates.length === 0) {
      result.status = 'canonical';
    } else if (allMatched && result.ambiguities.length === 0 && result.duplicates.length === 0) {
      result.status = 'needs_confirm';
    } else {
      result.status = 'needs_ai';
    }
    return result;
  }

  function mappingComplete(mapping, tables) {
    const sheets = ['Invoices', 'Orders', 'Buyers'];
    for (let s = 0; s < sheets.length; s++) {
      const sheet = sheets[s];
      if (!tables[sheet] || !mapping || !mapping[sheet]) return { ok: false, error: 'Missing sheet ' + sheet + '.' };
      const used = {};
      for (const role of REQUIRED_ROLES[sheet]) {
        const idx = mapping[sheet][role];
        if (typeof idx !== 'number' || idx < 0 || idx >= tables[sheet].headers.length) {
          return { ok: false, error: sheet + ': choose a column for "' + ROLE_LABELS[role] + '".' };
        }
        if (used[idx] != null) {
          return { ok: false, error: sheet + ': column ' + colLetter(idx) + ' is assigned to two fields.' };
        }
        used[idx] = role;
      }
    }
    return { ok: true };
  }

  /* ---------- Verification ---------- */

  function isValidDay(s) {
    if (typeof s !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(s) || s.startsWith('0000')) return false;
    const d = new Date(s + 'T00:00:00Z');
    return Number.isFinite(d.getTime()) && d.toISOString().slice(0, 10) === s;
  }

  function validPeriod(row) {
    return (!row.valid_from || isValidDay(row.valid_from)) &&
      (!row.valid_until || isValidDay(row.valid_until)) &&
      (!row.valid_from || !row.valid_until || row.valid_from <= row.valid_until);
  }

  function isActive(row, batchDate) {
    return isValidDay(batchDate) && validPeriod(row) &&
      (!row.valid_from || row.valid_from <= batchDate) &&
      (!row.valid_until || row.valid_until >= batchDate);
  }

  function groupRows(rows, key) {
    const groups = new Map();
    rows.forEach(function (row) {
      if (!row[key]) return;
      if (!groups.has(row[key])) groups.set(row[key], []);
      groups.get(row[key]).push(row);
    });
    return groups;
  }

  function buildObjects(tables, mapping, sheet) {
    const t = tables[sheet];
    const map = mapping[sheet];
    const out = [];
    (t.rows || []).forEach(function (row, r) {
      // Skip completely empty rows.
      const empty = (row || []).every(function (c) { return String(c == null ? '' : c).trim() === ''; });
      if (empty) return;
      const o = { _row: r };
      Object.keys(map).forEach(function (role) {
        const idx = map[role];
        o[role] = String(row[idx] == null ? '' : row[idx]).trim();
        o['_' + role + '_ref'] = cellRef(idx, r);
      });
      out.push(o);
    });
    return out;
  }

  function verify(tables, mapping, batchDate) {
    const inv = buildObjects(tables, mapping, 'Invoices');
    const ord = buildObjects(tables, mapping, 'Orders');
    const buy = buildObjects(tables, mapping, 'Buyers');

    const invoicesById = groupRows(inv, 'invoice_id');
    const ordersByPo = groupRows(ord, 'po');
    const buyersById = groupRows(buy, 'entity_id');
    const ownersByAddress = groupRows(buy.filter(b => isActive(b, batchDate)), 'peppol_id');
    const invalidByAddress = groupRows(buy.filter(b => !validPeriod(b)), 'peppol_id');

    const results = [];
    inv.forEach(function (i) {
      const res = {
        invoice: i.invoice_id || '(no invoice number)',
        po: i.po,
        buyerRef: i.buyer_ref,
        vatTrn: i.vat_trn,
        current: i.peppol_id,
        decision: 'HOLD',
        code: '',
        reason: '',
        requiredAction: '',
        evidence: '',
        newAddress: '',
        correct: '',
        billTo: '',
        shipTo: '',
        buyerName: '',
        currentOwner: '',
        origin: {
          invoiceRow: i._row + 2,
          invoiceRef: 'Invoices!' + i._invoice_id_ref,
          poRef: 'Invoices!' + i._po_ref,
          poCell: i._po_ref,
          buyerRefRef: 'Invoices!' + i._buyer_ref_ref,
          addrRef: 'Invoices!' + i._peppol_id_ref,
          addrCell: i._peppol_id_ref,
          vatRef: 'Invoices!' + i._vat_trn_ref
        },
        source: 'Invoice ' + i._invoice_id_ref
      };
      const hold = function (code, reason, action, evidence) {
        res.decision = 'HOLD';
        res.code = code;
        res.reason = reason;
        res.requiredAction = action || 'Review manually before any change.';
        res.evidence = evidence || res.origin.poRef;
        return res;
      };

      // Approvals are keyed by invoice number. No member of a duplicate set is eligible.
      if (!i.invoice_id) {
        return results.push(hold('INVOICE_MISSING', 'The invoice number is missing.',
          'Provide a unique invoice number and run verification again.', res.origin.invoiceRef));
      }
      const duplicates = invoicesById.get(i.invoice_id);
      if (duplicates.length > 1) {
        return results.push(hold('DUPLICATE_INVOICE', 'Invoice number ' + i.invoice_id + ' appears in ' + duplicates.length + ' rows.',
          'Resolve duplicate invoice numbers and run verification again.',
          res.origin.invoiceRef + ' (duplicate set starts at Invoices!' + duplicates[0]._invoice_id_ref + ')'));
      }
      if (!isValidDay(batchDate)) {
        return results.push(hold('BATCH_DATE_INVALID', 'The batch date is missing or invalid.',
          'Enter a calendar date in YYYY-MM-DD format and run verification again.', 'Batch date'));
      }

      // 1. Purchase order must exist and be unique.
      if (!i.po) {
        return results.push(hold('ORDER_MISSING', 'No purchase order is stated on the invoice.', 'Request the purchase order or written buyer confirmation.', res.origin.poRef));
      }
      const orders = ordersByPo.get(i.po) || [];
      if (orders.length === 0) {
        return results.push(hold('ORDER_NOT_FOUND',
          'Order ' + i.po + ' was not found in Orders, so the bill-to company cannot be established.',
          'Request the missing order or written confirmation from the buyer. Do not guess from the VAT number.',
          res.origin.poRef));
      }
      if (orders.length > 1) {
        const refs = orders.map(function (o) { return 'Orders!' + o._po_ref; });
        const detail = orders.map(function (o) { return 'Orders!' + o._po_ref + ' → bill-to ' + (o.bill_to || '(empty)'); }).join('; ');
        return results.push(hold('DUPLICATE_ORDER',
          'Order number ' + i.po + ' appears in ' + orders.length + ' order rows (' + detail + '). The agent will not choose one.',
          'Ask the buyer which order record is authoritative.',
          res.origin.poRef + ' → ' + refs.join(', ')));
      }

      const order = orders[0];
      res.billTo = order.bill_to;
      res.shipTo = order.ship_to;
      const orderEvidence = 'Orders!' + order._po_ref + ',' + order._bill_to_ref + (order.ship_to ? ',' + order._ship_to_ref : '');

      if (!order.bill_to) {
        return results.push(hold('BILL_TO_MISSING', 'Order ' + i.po + ' has no bill-to entity.', 'Request a complete order record.', res.origin.poRef + ' → ' + orderEvidence));
      }

      // 2. Independent contract reference must agree with the order's bill-to.
      if (!i.buyer_ref) {
        return results.push(hold('BUYER_REF_MISSING',
          'The invoice has no independent buyer reference from the contract, so the order cannot be corroborated.',
          'Provide the contract buyer reference or confirm the bill-to in writing.',
          res.origin.buyerRefRef + ' → ' + orderEvidence));
      }
      if (i.buyer_ref !== order.bill_to) {
        return results.push(hold('CONTRACT_CONFLICT',
          'Contract buyer ' + i.buyer_ref + ' conflicts with the bill-to on order ' + i.po + ' (' + order.bill_to + '). The order number ' + i.po + ' may be wrong.',
          'Verify the order number with the contract. Do not use the current address as evidence.',
          res.origin.buyerRefRef + ' (BuyerRef ' + i.buyer_ref + ') vs ' + orderEvidence + ' (Bill_to ' + order.bill_to + ')'));
      }

      // 3. Registry record for the bill-to entity, valid on the batch date.
      const allRecords = buyersById.get(order.bill_to) || [];
      function invalidDates(b) {
        return hold('REGISTRY_DATE_INVALID', 'Invalid registry period for ' + b.entity_id + ' (' + b.valid_from + ' to ' + b.valid_until + ').',
          'Check both calendar dates and their order. Use YYYY-MM-DD.',
          'Buyers!' + b._valid_from_ref + ',' + b._valid_until_ref);
      }
      const invalid = allRecords.find(b => !validPeriod(b));
      if (invalid) return results.push(invalidDates(invalid));
      const active = allRecords.filter(function (b) { return isActive(b, batchDate); });
      if (allRecords.length === 0) {
        return results.push(hold('ENTITY_NOT_FOUND',
          'Buyer ' + order.bill_to + ' is not in the confirmed buyer registry.',
          'Request a current registry record for ' + order.bill_to + '.',
          res.origin.poRef + ' → ' + orderEvidence));
      }
      if (active.length === 0) {
        if (allRecords.some(b => b.valid_from > batchDate)) {
          return results.push(hold('REGISTRY_INACTIVE', 'No confirmation for ' + order.bill_to + ' is active on ' + batchDate + '.',
            'Request a confirmation covering the batch date.',
            allRecords.map(b => 'Buyers!' + b._valid_from_ref + ',' + b._valid_until_ref).join('; ')));
        }
        const latest = allRecords.map(function (b) { return b.valid_until || 'no end date'; }).sort().pop();
        return results.push(hold('REGISTRY_EXPIRED',
          'The registry confirmation for ' + order.bill_to + ' expired on ' + latest + ' and is not valid on ' + batchDate + '.',
          'Request a current written confirmation of the address. Do not reuse the previous address.',
          'Buyers!' + allRecords[0]._entity_id_ref + ' … Valid_until ' + latest + ' (batch date ' + batchDate + ')'));
      }
      if (active.length > 1) {
        const tins = active.map(function (b) { return b._row + 2 + ': ' + b.peppol_id + ' (' + b.valid_from + ' → ' + b.valid_until + ')'; });
        return results.push(hold('CONFLICTING_RECORDS',
          active.length + ' active registry records exist for ' + order.bill_to + ' (' + tins.join('; ') + '). The agent will not pick by row order.',
          'Ask the buyer to resolve which registry record is current.',
          'Buyers rows ' + active.map(function (b) { return b._row + 2; }).join(', ')));
      }

      const buyer = active[0];
      res.buyerName = buyer.legal_name;
      const buyerEvidence = 'Buyers!' + buyer._entity_id_ref + ',' + buyer._peppol_id_ref;

      // 4. Scheme confirmation and address format.
      if (buyer.scheme !== SCHEME || !SCHEME_RE.test(buyer.peppol_id)) {
        return results.push(hold('SCHEME_UNCONFIRMED',
          'Address scheme ' + SCHEME + ' is not confirmed for ' + order.bill_to + ' (scheme "' + (buyer.scheme || 'missing') + '", address "' + (buyer.peppol_id || 'missing') + '"). The agent will not invent or complete an address.',
          'Request the full confirmed Peppol address, including scheme ' + SCHEME + '.',
          res.origin.poRef + ' → ' + orderEvidence + ' → ' + buyerEvidence + ',' + buyer._scheme_ref));
      }

      // 5. VAT number must agree with the registry.
      if (!/^\d{15}$/.test(i.vat_trn) || !/^\d{15}$/.test(buyer.vat_trn)) {
        return results.push(hold('VAT_INVALID',
          'The invoice and buyer registry must each contain a 15-digit VAT TRN.',
          'Verify both VAT numbers before proceeding.',
          res.origin.vatRef + ' vs Buyers!' + buyer._vat_trn_ref));
      }
      if (i.vat_trn !== buyer.vat_trn) {
        return results.push(hold('VAT_MISMATCH',
          'VAT TRN on the invoice (' + (i.vat_trn || 'missing') + ') does not match the registry record for ' + order.bill_to + ' (' + buyer.vat_trn + ').',
          'Correct the VAT TRN or escalate to the tax team.',
          res.origin.vatRef + ' vs Buyers!' + buyer._vat_trn_ref));
      }

      // Both sides of a proposed change must have unambiguous ownership.
      for (const address of new Set([buyer.peppol_id, i.peppol_id])) {
        if (invalidByAddress.has(address)) return results.push(invalidDates(invalidByAddress.get(address)[0]));
        const records = ownersByAddress.get(address) || [];
        if (new Set(records.map(b => b.entity_id)).size > 1) {
          return results.push(hold('AMBIGUOUS_ADDRESS', 'Peppol address ' + address + ' is active for multiple entities on ' + batchDate + '.',
            'Confirm which entity owns the address and correct the registry.',
            records.map(b => 'Buyers!' + b._entity_id_ref + ',' + b._peppol_id_ref).join('; ')));
        }
      }
      res.correct = buyer.peppol_id;
      res.buyer = {
        id: buyer.entity_id, name: buyer.legal_name, vat: buyer.vat_trn,
        addr: buyer.peppol_id, rowRef: 'Buyers!' + (buyer._row + 2),
        evidence: buyerEvidence
      };

      // 6. Compare current address with the confirmed address of the bill-to.
      if (i.peppol_id === buyer.peppol_id) {
        res.decision = 'MATCH';
        res.code = 'MATCH';
        res.reason = 'The invoice address equals the confirmed Peppol address of ' + buyer.legal_name + ' (' + order.bill_to + ').';
        res.requiredAction = 'Keep the address unchanged.';
        res.evidence = res.origin.poRef + ',' + res.origin.addrCell + ' → ' + orderEvidence + ' → ' + buyerEvidence;
        return results.push(res);
      }

      if (i.peppol_id === '') {
        res.decision = 'FILL';
        res.code = 'FILL';
        res.newAddress = buyer.peppol_id;
        res.reason = 'The invoice address is empty. Order ' + i.po + ' and contract reference ' + i.buyer_ref + ' both identify ' + buyer.legal_name + ' (' + order.bill_to + ').';
        res.requiredAction = 'Approve the confirmed address from the registry.';
        res.evidence = res.origin.poRef + ',' + res.origin.addrCell + ' (empty) → ' + orderEvidence + ' → ' + buyerEvidence;
        return results.push(res);
      }

      const owners = ownersByAddress.get(i.peppol_id) || [];
      if (owners.length === 0) {
        return results.push(hold('UNKNOWN_ADDRESS',
          'The invoice address ' + i.peppol_id + ' does not belong to any active buyer in the confirmed registry.',
          'Request a verified address. The agent will not replace an unknown address.',
          res.origin.addrRef + ' → ' + orderEvidence + ' → ' + buyerEvidence));
      }
      // Multiple distinct owners were excluded above. Check the entire entity
      // for overlapping confirmations, including those for a different address.
      const owner = owners[0];
      const ownerEvidence = res.origin.addrRef + ' → Buyers!' + owner._entity_id_ref + ',' + owner._peppol_id_ref;
      if (!owner.entity_id) {
        return results.push(hold('OWNER_ID_MISSING', 'The current address has no confirmed owner ID.',
          'Request the entity ID of the current address owner.', ownerEvidence));
      }
      const ownerRecords = buyersById.get(owner.entity_id);
      const invalidOwner = ownerRecords.find(b => !validPeriod(b));
      if (invalidOwner) return results.push(invalidDates(invalidOwner));
      const activeOwner = ownerRecords.filter(b => isActive(b, batchDate));
      if (activeOwner.length !== 1) {
        return results.push(hold('CONFLICTING_RECORDS',
          'Multiple active registry records exist for the current address owner ' + owner.entity_id + '.',
          'Confirm which registry record is current.',
          activeOwner.map(b => 'Buyers!' + b._entity_id_ref + ',' + b._peppol_id_ref).join('; ')));
      }
      if (owner.scheme !== SCHEME || !SCHEME_RE.test(owner.peppol_id)) {
        return results.push(hold('SCHEME_UNCONFIRMED',
          'The current address or its scheme is invalid for ' + owner.entity_id + '.',
          'Verify the full address and scheme ' + SCHEME + '.', ownerEvidence + ',' + owner._scheme_ref));
      }
      if (owner.vat_trn !== buyer.vat_trn || owner.entity_id === order.bill_to) {
        return results.push(hold('ADDRESS_OUTSIDE_GROUP',
          'The invoice address belongs to ' + owners[0].entity_id + ', which is not another member of the same VAT group.',
          'Escalate the address conflict to the tax team.',
          res.origin.addrRef + ' → ' + orderEvidence + ' → ' + buyerEvidence));
      }

      res.currentOwner = owner.legal_name + ' (' + owner.entity_id + ')';
      res.decision = 'REPLACE';
      res.code = 'REPLACE';
      res.newAddress = buyer.peppol_id;
      res.reason = 'Order ' + i.po + ' and contract reference ' + i.buyer_ref + ' both name ' + buyer.legal_name + ' (' + order.bill_to + ') as the bill-to. The invoice currently carries the address of ' + owner.legal_name + ' (' + owner.entity_id + '). Both companies share VAT TRN ' + buyer.vat_trn + '.';
      res.requiredAction = 'Approve replacing ' + i.peppol_id + ' with ' + buyer.peppol_id + '.';
      res.evidence = res.origin.poRef + ',' + res.origin.addrCell + ' → ' + orderEvidence + ' → ' + buyerEvidence;
      results.push(res);
    });

    return results;
  }

  /* ---------- Export workbook ---------- */

  function finalRows(run, approvals) {
    const reviewed = [];
    const hold = [];
    const audit = [];
    run.results.forEach(function (r) {
      const decision = approvals[r.invoice];
      let status = 'Hold';
      let human = 'Not requested';
      let action = r.decision;
      let newAddr = '';
      let reason = r.reason;
      let required = r.requiredAction;
      let approved = 'N/A';

      if (r.decision === 'MATCH') {
        status = 'Reviewed';
        newAddr = r.current;
        human = 'N/A (no change needed)';
        approved = 'N/A';
      } else if (r.decision === 'REPLACE' || r.decision === 'FILL') {
        if (decision === 'approved') {
          status = 'Reviewed';
          newAddr = r.newAddress;
          human = 'Approved';
          approved = 'Yes';
        } else if (decision === 'rejected') {
          status = 'Hold';
          human = 'Rejected';
          action = r.decision + '_REJECTED';
          reason = 'Human rejected the proposed ' + (r.decision === 'REPLACE' ? 'replacement' : 'fill') + '. ' + r.reason;
          required = 'Review manually; the address was not changed.';
          approved = 'No';
        } else {
          status = 'Hold';
          human = 'Not decided (held)';
          action = r.decision + '_PENDING';
          reason = 'Proposed change was not approved by a human. ' + r.reason;
          required = 'Approve or reject the proposal, then export again.';
          approved = 'Pending';
        }
      } else {
        human = 'N/A (held by agent)';
      }

      if (status === 'Reviewed') {
        reviewed.push([
          r.invoice, r.po, r.buyerRef, r.billTo, r.buyerName, r.vatTrn,
          r.current, newAddr, r.decision === 'MATCH' ? 'No change' : (r.decision === 'REPLACE' ? 'Replaced' : 'Filled'),
          reason, r.evidence, human, run.id
        ]);
      } else {
        hold.push([
          r.invoice, r.po, r.buyerRef, r.current, reason, required, r.evidence, run.id
        ]);
      }

      audit.push([
        r.invoice, r.po, r.buyerRef, r.billTo, r.shipTo, r.vatTrn,
        r.current, newAddr, action, status, reason, r.evidence, human, run.id
      ]);
    });
    return { reviewed: reviewed, hold: hold, audit: audit };
  }

  function buildExportSheets(run, approvals, meta) {
    const f = finalRows(run, approvals);
    const summary = [
      ['BillTo Check — reviewed invoice batch'],
      ['Internal review workbook. Not a tax document. Nothing was sent to Peppol or the FTA.'],
      [],
      ['Run ID', run.id],
      ['Rule version', RULES_VERSION],
      ['Batch date', meta.batchDate],
      ['Generated at', meta.generatedAt],
      ['Mapping source', run.mappingSource || 'Canonical schema (auto)'],
      ['Invoices checked', run.results.length],
      ['Reviewed', f.reviewed.length],
      ['Held for review', f.hold.length],
      ['Audit rows', f.audit.length],
      ['Completeness check', (f.reviewed.length + f.hold.length === run.results.length && f.audit.length === run.results.length) ? 'PASS' : 'FAIL'],
      [],
      ['Note', 'Identifiers are stored as text. The source workbook was opened read-only and never re-saved.']
    ];
    const reviewed = [
      ['Invoice', 'PO', 'BuyerRef', 'Bill_to_ID', 'Legal_name', 'VAT_TRN', 'Previous_Peppol_ID', 'Approved_Peppol_ID', 'Action', 'Reason', 'Evidence', 'Human_decision', 'Run_ID'],
      ...f.reviewed
    ];
    const hold = [
      ['Invoice', 'PO', 'BuyerRef', 'Current_Peppol_ID', 'Reason', 'Required_action', 'Evidence', 'Run_ID'],
      ...f.hold
    ];
    const audit = [
      ['Invoice', 'PO', 'BuyerRef', 'Bill_to_ID', 'Ship_to_ID', 'VAT_TRN', 'Old_Peppol_ID', 'New_Peppol_ID', 'Agent_decision', 'Status', 'Reason', 'Evidence', 'Human_decision', 'Run_ID'],
      ...f.audit
    ];
    return {
      sheets: [
        { name: 'Summary', rows: summary, widths: [26, 90] },
        { name: 'Reviewed', rows: reviewed, widths: [10, 10, 10, 10, 20, 20, 22, 22, 10, 70, 55, 22, 10] },
        { name: 'Hold', rows: hold, widths: [10, 10, 10, 22, 70, 55, 55, 10] },
        { name: 'Audit', rows: audit, widths: [10, 10, 10, 10, 10, 20, 22, 22, 16, 10, 70, 55, 22, 10] }
      ],
      counts: { reviewed: f.reviewed.length, hold: f.hold.length, audit: f.audit.length, total: run.results.length }
    };
  }

  function hashString(str) {
    // FNV-1a 32-bit, hex; used only for change detection inside one browser tab.
    let h = 0x811c9dc5;
    for (let k = 0; k < str.length; k++) {
      h ^= str.charCodeAt(k);
      h = Math.imul(h, 0x01000193) >>> 0;
    }
    return ('00000000' + h.toString(16)).slice(-8);
  }

  function dataHash(tables, mapping, batchDate) {
    return hashString(JSON.stringify({ t: tables, m: mapping || null, d: batchDate }));
  }

  global.BillToEngine = {
    RULES_VERSION: RULES_VERSION,
    CANONICAL_HEADERS: CANONICAL_HEADERS,
    REQUIRED_ROLES: REQUIRED_ROLES,
    ROLE_LABELS: ROLE_LABELS,
    sampleTables: sampleTables,
    analyzeSchema: analyzeSchema,
    mappingComplete: mappingComplete,
    verify: verify,
    buildExportSheets: buildExportSheets,
    finalRows: finalRows,
    dataHash: dataHash,
    colLetter: colLetter,
    cellRef: cellRef,
    isActive: isActive,
    isValidDay: isValidDay
  };
})(window);
