'use strict';

const assert = require('node:assert/strict');
const test = require('node:test');
global.window = {};
require('../engine.js');
const E = window.BillToEngine;
const day = '2026-12-29';
const verify = (tables, date = day) => E.verify(tables, E.analyzeSchema(tables).mapping, date);

function held(row, code) {
  assert.equal(row.decision, 'HOLD');
  assert.equal(row.code, code);
  assert.equal(row.newAddress, '');
  assert.ok(row.evidence && row.reason && row.requiredAction);
}

test('sample decisions and buyer references remain consistent', () => {
  const results = verify(E.sampleTables());
  assert.equal(E.RULES_VERSION, 'billto-rules-1.1');
  assert.deepEqual(results.map(r => r.decision), ['MATCH', 'REPLACE', 'FILL', 'HOLD']);
  assert.equal(results[1].buyer.rowRef, 'Buyers!3');
});

test('missing numbers and every duplicate stay held even with a matching approval', () => {
  const t = E.sampleTables();
  t.Invoices.rows[0][0] = ' I-102 ';
  t.Invoices.rows[2][0] = ' ';
  t.Invoices.rows[3][0] = 'I-102';
  const results = verify(t);
  results.forEach((row, i) => {
    held(row, i === 2 ? 'INVOICE_MISSING' : 'DUPLICATE_INVOICE');
    assert.ok(row.evidence.includes('Invoices!A' + (i + 2)));
  });
  const out = E.finalRows({ id: 'test', results }, { 'I-102': 'approved', '(no invoice number)': 'approved' });
  assert.equal(out.reviewed.length, 0);
  assert.equal(out.hold.length, 4);
  assert.equal(out.audit.length, 4);
  assert.ok(out.audit.every(row => row[7] === '' && row[8] === 'HOLD'));
});

test('shared active address blocks match, fill and either side of replacement', () => {
  for (const index of [0, 1]) {
    const t = E.sampleTables();
    const other = t.Buyers.rows[index].slice();
    other[0] = 'E-3';
    other[1] = 'Third LLC';
    other[5] = day;
    t.Buyers.rows.push(other);
    const results = verify(t);
    held(results[1], 'AMBIGUOUS_ADDRESS');
    held(results[index === 0 ? 0 : 2], 'AMBIGUOUS_ADDRESS');
    assert.ok(results[1].evidence.includes('Buyers!A4'));
    other[5] = '';
    other[6] = '2026-12-28';
    assert.equal(verify(t)[1].decision, 'REPLACE');
  }
});

test('equal missing or malformed VAT numbers cannot justify any decision', () => {
  for (const vat of ['', '12345678901234', '1234567890123456', '12345678901234x']) {
    const t = E.sampleTables();
    t.Buyers.rows.forEach(row => { row[2] = vat; });
    t.Invoices.rows.forEach(row => { row[3] = vat; });
    verify(t).slice(0, 3).forEach(row => held(row, 'VAT_INVALID'));
  }
});

test('replacement requires a confirmed current owner, scheme and address', () => {
  for (const [col, value, code] of [[0, ' ', 'OWNER_ID_MISSING'], [4, '9999', 'SCHEME_UNCONFIRMED'], [3, 'oops', 'SCHEME_UNCONFIRMED']]) {
    const t = E.sampleTables();
    t.Buyers.rows[0][col] = value;
    if (col === 3) t.Invoices.rows[1][4] = value;
    held(verify(t)[1], code);
  }
});

test('replacement requires exactly one active record for the owner entity', () => {
  for (const [col, value] of [[2, 'different'], [3, '0235:9999999999']]) {
    const t = E.sampleTables();
    const other = t.Buyers.rows[0].slice();
    other[col] = value;
    t.Buyers.rows.push(other);
    held(verify(t)[1], 'CONFLICTING_RECORDS');
    other[6] = '2026-12-28';
    assert.equal(verify(t)[1].decision, 'REPLACE');
  }
});

test('constructor is a regular header on every sheet', () => {
  const t = E.sampleTables();
  for (const table of Object.values(t)) table.headers.push('constructor', 'constructor');
  assert.equal(E.analyzeSchema(t).duplicates.length, 3);
});

test('an expired current owner cannot support a replacement', () => {
  const t = E.sampleTables();
  t.Buyers.rows[0][6] = '2026-12-28';
  held(verify(t)[1], 'UNKNOWN_ADDRESS');
});

test('invalid batch dates fail closed, including calendar rollover and trailing text', () => {
  for (const date of ['', null, '2026-02-29', '2026-04-31', '2026-00-01', '2026-12-29x', '0000-01-01']) {
    assert.equal(E.isActive({}, date), false);
    verify(E.sampleTables(), date).forEach(r => held(r, 'BATCH_DATE_INVALID'));
  }
  assert.equal(E.isActive({ valid_from: '2028-02-29', valid_until: '2028-02-29' }, '2028-02-29'), true);
  assert.equal(E.isActive({ valid_from: '', valid_until: '' }, day), true);
});

test('malformed or reversed registry dates block both current and target ownership', () => {
  for (const [from, until] of [['2026-02-30', ''], ['', '2027-02-29'], ['2027-01-01', '2026-01-01']]) {
    const t = E.sampleTables();
    t.Buyers.rows[0][5] = from;
    t.Buyers.rows[0][6] = until;
    const results = verify(t);
    held(results[0], 'REGISTRY_DATE_INVALID');
    held(results[1], 'REGISTRY_DATE_INVALID');
    assert.equal(results[2].decision, 'FILL');
  }
});
