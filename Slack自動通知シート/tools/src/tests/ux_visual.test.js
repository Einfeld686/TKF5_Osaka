const test = require('node:test');
const assert = require('node:assert/strict');
const {
  buildUxState,
  evaluateUxContract,
  EXPECTED_HEADERS,
  EXPECTED_MENU_ORDER
} = require('../ux_state');

test('UI contract should pass', () => {
  const state = buildUxState();
  const report = evaluateUxContract(state);

  assert.equal(report.fail, 0, report.checks.filter((c) => !c.ok).map((c) => `${c.id}: ${c.detail}`).join('\n'));
});

test('Setup header and menu order should match contract', () => {
  const state = buildUxState();

  assert.deepEqual(state.headers, EXPECTED_HEADERS);
  assert.deepEqual(state.menuLabels, EXPECTED_MENU_ORDER);
});

test('Setup data should start on row 2', () => {
  const state = buildUxState();
  assert.ok(state.rows.length > 0);
  assert.equal(state.rows[0].rowNum, 2);
});

test('Scenario should include 正常 / ERROR / SKIP statuses', () => {
  const state = buildUxState();
  const statuses = state.rows.map((r) => r['状態']);

  assert.ok(statuses.includes('正常（通知対象）'));
  assert.ok(statuses.includes('SKIP: disabled'));
  assert.ok(statuses.some((s) => s.startsWith('ERROR: URL重複')));
  assert.ok(statuses.some((s) => s.startsWith('ERROR: URL/IDが不正です')));
});

test('SKIP row should have dedicated style', () => {
  const state = buildUxState();
  const skipRow = state.rows.find((r) => r['状態'] === 'SKIP: disabled');

  assert.ok(skipRow);
  assert.equal(skipRow.rowBg, '#F3F4F6');
  assert.equal(skipRow.statusColor, '#6B7280');
});

test('Setup headers should distinguish required and auto columns', () => {
  const state = buildUxState();
  const bg = state.headerBackgrounds;

  assert.equal(bg['有効'], '#ECF2FB');
  assert.equal(bg['対象シートURL'], '#FFF4D6');
  assert.equal(bg['Slack通知先URL'], '#FFF4D6');
  assert.equal(bg['拠点ID'], '#EEF2F7');
  assert.equal(bg['状態'], '#EEF2F7');
  assert.equal(bg['最終更新'], '#EEF2F7');
});
