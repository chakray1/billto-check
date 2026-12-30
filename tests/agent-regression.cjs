'use strict';
const assert = require('node:assert/strict');
const test = require('node:test');
global.window = {};
require('../engine.js');
require('../agent.js');
const E = window.BillToEngine, agent = window.BillToAgent;

function propose(tables) {
  const analysis = E.analyzeSchema(tables);
  agent.propose(tables, analysis.mapping, analysis);
  return analysis.mapping;
}

test('ambiguous customers never resolve from order agreement, even on a misleading order', () => {
  const t = agent.challenge();
  const m = propose(t);
  assert.equal(m.Invoices.buyer_ref, undefined);
  assert.match(agent.inspect(t, m, [2, 5]), /C 3\/3, F 2\/3/);
  t.Invoices.rows[1][1] = 'P-41';
  assert.match(agent.inspect(t, m, [2, 5]), /C 2\/3, F 3\/3/);
  assert.equal(propose(t).Invoices.buyer_ref, undefined);
  m.Invoices.buyer_ref = 2;
  assert.equal(E.verify(t, m, '2026-12-29')[1].code, 'CONTRACT_CONFLICT');
});

test('qualified buyer or order labels and tied invoice candidates require manual mapping', () => {
  for (const [col, role, label] of [[2, 'buyer_ref', 'Non-contractual buyer'], [2, 'buyer_ref', 'former contractual buyer'],
    [1, 'po', 'old order reference'], [1, 'po', 'shipping order reference']]) {
    const t = E.sampleTables();
    t.Invoices.headers[col] = label;
    assert.equal(propose(t).Invoices[role], undefined);
  }
  const t = agent.challenge();
  t.Invoices.headers.push('Invoice reference');
  assert.equal(propose(t).Invoices.invoice_id, undefined);
});
