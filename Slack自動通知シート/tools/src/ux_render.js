function escapeHtml(input) {
  return String(input == null ? '' : input)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/\"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function shortenText(value, max = 48) {
  const s = String(value || '');
  if (s.length <= max) return s;
  return `${s.slice(0, max - 1)}…`;
}

function getStatusHeader(state) {
  const expected = state && state.expected ? state.expected : {};
  if (expected.statusHeader) return expected.statusHeader;
  if (state && Array.isArray(state.headers) && state.headers.indexOf('状態') >= 0) return '状態';
  return '状態';
}

function isErrorStatus(text) {
  const value = String(text || '');
  return value.indexOf('ERROR:') === 0 || value.indexOf('エラー:') === 0;
}

function isSkipStatus(text) {
  const value = String(text || '');
  return value.indexOf('SKIP:') === 0 || value.indexOf('スキップ:') === 0;
}

function isUrlLikeHeader(state, header) {
  const expected = state && state.expected ? state.expected : {};
  const required = expected.requiredHeaders || [];
  return required.indexOf(header) >= 0;
}

function renderCell(state, header, value) {
  const raw = String(value || '');
  if (isUrlLikeHeader(state, header) && raw) {
    const label = shortenText(raw, 52);
    return `<span class="mono truncate" title="${escapeHtml(raw)}">${escapeHtml(label)}</span>`;
  }
  if (header === getStatusHeader(state)) {
    const cls = isErrorStatus(raw) ? 'status error' : (isSkipStatus(raw) ? 'status skip' : 'status ok');
    return `<span class="${cls}" title="${escapeHtml(raw)}">${escapeHtml(raw)}</span>`;
  }
  return escapeHtml(raw);
}

function renderRows(state) {
  const statusHeader = getStatusHeader(state);
  return state.rows
    .map((row) => {
      const rowStyle = row.rowBg ? ` style="background:${escapeHtml(row.rowBg)}"` : '';
      const cells = state.headers
        .map((header) => {
          const inner = renderCell(state, header, row[header]);
          if (header === statusHeader) {
            const style = row.statusColor ? ` style="color:${escapeHtml(row.statusColor)}"` : '';
            return `<td${style}>${inner}</td>`;
          }
          return `<td>${inner}</td>`;
        })
        .join('');
      return `<tr${rowStyle}><td class="rownum">${row.rowNum}</td>${cells}</tr>`;
    })
    .join('\n');
}

function renderChecks(report) {
  return report.checks
    .map((c) => {
      const cls = c.ok ? 'pass' : 'fail';
      const label = c.ok ? 'PASS' : 'FAIL';
      return `<li class="${cls}"><strong>${label}</strong> ${escapeHtml(c.id)}<details><summary>detail</summary><div>${escapeHtml(c.detail)}</div></details></li>`;
    })
    .join('\n');
}

function renderIssueList(state) {
  const statusHeader = getStatusHeader(state);
  const issues = state.rows
    .filter((row) => isErrorStatus(row[statusHeader]))
    .map((row) => ({ rowNum: row.rowNum, status: row[statusHeader] }));

  if (!issues.length) return '<p class="empty">エラー行はありません。</p>';
  return `<ul>${issues.map((x) => `<li><code>row ${x.rowNum}</code> ${escapeHtml(x.status)}</li>`).join('')}</ul>`;
}

function renderUxPreviewHtml(state, report, meta = {}) {
  const title = '設定 UI/UX プレビュー';
  const commit = meta.commit || 'unknown';
  const failChecks = report.checks.filter((c) => !c.ok);

  const colgroup = [
    '<col style="width:64px" />',
    ...state.headers.map((h) => `<col style="width:${Math.max(80, Number(state.columnWidths[h] || 140))}px" />`)
  ].join('');

  const headerHtml = [
    '<th>#</th>',
    ...state.headers.map((h) => {
      const note = escapeHtml(state.headerNotes[h] || '');
      const width = state.columnWidths[h] || '';
      const requiredHeaders = (state.expected && state.expected.requiredHeaders) ? state.expected.requiredHeaders : [];
      const autoHeaders = (state.expected && state.expected.autoHeaders) ? state.expected.autoHeaders : [];
      const cls = requiredHeaders.indexOf(h) >= 0
        ? 'required'
        : (autoHeaders.indexOf(h) >= 0 ? 'auto' : '');
      const classAttr = cls ? ` class="${cls}"` : '';
      return `<th${classAttr} title="${note}">${escapeHtml(h)}<small>${width ? `${width}px` : '-'}</small></th>`;
    })
  ].join('');

  const menuHtml = state.menuLabels.map((x) => `<li>${escapeHtml(x)}</li>`).join('');
  const protectedHtml = state.protectedHeaders.map((x) => `<li>${escapeHtml(x)}</li>`).join('');

  return `<!doctype html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>${escapeHtml(title)}</title>
<style>
:root {
  --bg: #f4f7fb;
  --card: #ffffff;
  --line: #d6dfeb;
  --text: #1e293b;
  --muted: #5f6d83;
  --pass: #0f8f4f;
  --fail: #b3261e;
  --skip: #64748b;
}
* { box-sizing: border-box; }
body {
  margin: 0;
  color: var(--text);
  font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
  background: linear-gradient(180deg, #eff5ff 0%, var(--bg) 40%, #f7f9fc 100%);
}
.main {
  width: 1820px;
  margin: 24px auto;
  display: grid;
  grid-template-columns: 1fr 460px;
  gap: 20px;
}
.card {
  background: var(--card);
  border: 1px solid var(--line);
  border-radius: 14px;
  box-shadow: 0 8px 22px rgba(15, 23, 42, 0.08);
}
.head {
  padding: 16px 20px;
  border-bottom: 1px solid var(--line);
}
.head h1 { margin: 0; font-size: 22px; }
.meta {
  margin-top: 6px;
  color: var(--muted);
  font-size: 12px;
}
.table-wrap {
  padding: 14px;
  overflow-x: auto;
}
table {
  border-collapse: collapse;
  table-layout: fixed;
}
th, td {
  border: 1px solid var(--line);
  padding: 8px 9px;
  font-size: 13px;
  vertical-align: top;
  line-height: 1.4;
  white-space: normal;
  word-break: break-word;
}
th {
  background: #ecf2fb;
  text-align: left;
  position: sticky;
  top: 0;
  z-index: 1;
}
th.required {
  background: #fff4d6;
}
th.auto {
  background: #eef2f7;
}
th small {
  display: block;
  margin-top: 2px;
  color: var(--muted);
  font-weight: 400;
}
.mono {
  font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;
}
.truncate {
  display: inline-block;
  max-width: 100%;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
  vertical-align: bottom;
}
.rownum {
  text-align: center;
  color: var(--muted);
  background: #f8fbff;
  font-weight: 600;
}
.status {
  display: inline-block;
  padding: 3px 8px;
  border-radius: 999px;
  font-weight: 700;
  border: 1px solid transparent;
}
.status.ok { background: #e7f7ee; color: #0f8f4f; border-color: #bce4cf; }
.status.error { background: #fee9e7; color: #b3261e; border-color: #f6c5c0; }
.status.skip { background: #eef2f7; color: #6b7280; border-color: #d7dde6; }
.side { padding: 16px 18px; }
.summary {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 8px;
  margin-bottom: 10px;
}
.metric {
  background: #f8fbff;
  border: 1px solid var(--line);
  border-radius: 10px;
  padding: 8px 10px;
}
.metric .k { color: var(--muted); font-size: 11px; }
.metric .v { font-size: 21px; font-weight: 700; }
ul { margin: 8px 0 0; padding-left: 18px; }
li { margin-bottom: 7px; font-size: 12px; }
li.pass > strong { color: var(--pass); }
li.fail > strong { color: var(--fail); }
details {
  margin-top: 2px;
  color: var(--muted);
}
summary {
  cursor: pointer;
  font-size: 11px;
}
.empty {
  font-size: 12px;
  color: var(--muted);
  margin: 10px 0 0;
}
.fail-box {
  margin-top: 10px;
  padding: 10px;
  border-radius: 10px;
  border: 1px solid #f6cbc8;
  background: #fff3f2;
}
.fail-box h4 {
  margin: 0 0 6px;
  color: var(--fail);
  font-size: 13px;
}
.bottom {
  width: 1820px;
  margin: 0 auto 24px;
  display: grid;
  grid-template-columns: 1fr 1fr 1fr 1fr;
  gap: 20px;
}
.panel { padding: 14px 16px; }
.panel h3 { margin: 0 0 10px; font-size: 14px; }
.legend code {
  background: #f3f6fb;
  border-radius: 6px;
  padding: 2px 6px;
}
</style>
</head>
<body>
<section class="main">
  <article class="card">
    <div class="head">
      <h1>${escapeHtml(title)}</h1>
      <div class="meta">generated: ${escapeHtml(state.generatedAt)} / commit: ${escapeHtml(commit)}</div>
    </div>
    <div class="table-wrap">
      <table>
        <colgroup>${colgroup}</colgroup>
        <thead><tr>${headerHtml}</tr></thead>
        <tbody>${renderRows(state)}</tbody>
      </table>
    </div>
  </article>

  <aside class="card side">
    <div class="summary">
      <div class="metric"><div class="k">PASS</div><div class="v">${report.pass}</div></div>
      <div class="metric"><div class="k">FAIL</div><div class="v">${report.fail}</div></div>
      <div class="metric"><div class="k">行数</div><div class="v">${state.rows.length}</div></div>
      <div class="metric"><div class="k">固定行</div><div class="v">${state.frozenRows}</div></div>
    </div>
    <h3>要修正一覧</h3>
    ${renderIssueList(state)}
    <h3>契約チェック</h3>
    <ul>${renderChecks(report)}</ul>
    ${failChecks.length ? `<div class="fail-box"><h4>失敗項目</h4><ul>${failChecks.map((c) => `<li>${escapeHtml(c.id)}</li>`).join('')}</ul></div>` : ''}
  </aside>
</section>

<section class="bottom">
  <article class="card panel">
    <h3>メニュー順</h3>
    <ul>${menuHtml}</ul>
  </article>
  <article class="card panel">
    <h3>保護列</h3>
    <ul>${protectedHtml}</ul>
  </article>
  <article class="card panel legend">
    <h3>状態凡例</h3>
    <ul>
      <li><code>正常（通知対象）</code> 正常同期（緑ラベル）</li>
      <li><code>ERROR:</code> 入力/接続エラー（行背景が赤）</li>
      <li><code>SKIP: disabled</code> 無効化済み（行背景がグレー）</li>
    </ul>
  </article>
  <article class="card panel">
    <h3>クイック手順</h3>
    <ul>
      <li>設定シートは2行目から入力</li>
      <li><code>拠点スプレッドシートURL</code> と <code>Slack通知Webhook URL</code> を入力</li>
      <li>「設定反映」を実行</li>
      <li>赤行が残っていないことを確認</li>
    </ul>
  </article>
</section>
</body>
</html>`;
}

module.exports = {
  renderUxPreviewHtml
};
