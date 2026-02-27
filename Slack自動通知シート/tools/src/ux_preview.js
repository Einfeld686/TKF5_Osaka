const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');
const { buildUxState, evaluateUxContract } = require('./ux_state');
const { renderUxPreviewHtml } = require('./ux_render');

const OUTPUT_DIR = path.join(__dirname, '../output');
const HTML_PATH = path.join(OUTPUT_DIR, 'setup-ui-preview.html');
const JSON_PATH = path.join(OUTPUT_DIR, 'setup-ui-state.json');

function ensureOutputDir() {
  fs.mkdirSync(OUTPUT_DIR, { recursive: true });
}

function resolveGitCommit() {
  try {
    const repoRoot = path.join(__dirname, '..', '..');
    return execSync('git rev-parse --short HEAD', { cwd: repoRoot }).toString().trim();
  } catch (_) {
    return 'unknown';
  }
}

function generatePreview(options = {}) {
  const openPreview = options.openPreview !== false;

  ensureOutputDir();
  const state = buildUxState();
  const report = evaluateUxContract(state);

  fs.writeFileSync(JSON_PATH, JSON.stringify({ state, report }, null, 2), 'utf8');

  const html = renderUxPreviewHtml(state, report, { commit: resolveGitCommit() });
  fs.writeFileSync(HTML_PATH, html, 'utf8');

  if (openPreview && process.platform === 'darwin') {
    try {
      execSync(`open "${HTML_PATH}"`, { stdio: 'ignore' });
    } catch (e) {
      console.warn('[ux:preview] open コマンドに失敗しました。HTMLを手動で開いてください。');
    }
  }

  console.log(`[ux:preview] HTML: ${HTML_PATH}`);
  console.log(`[ux:preview] JSON: ${JSON_PATH}`);

  return {
    outputDir: OUTPUT_DIR,
    htmlPath: HTML_PATH,
    jsonPath: JSON_PATH,
    state,
    report
  };
}

if (require.main === module) {
  const noOpen = process.argv.includes('--no-open');
  generatePreview({ openPreview: !noOpen });
}

module.exports = {
  generatePreview,
  OUTPUT_DIR,
  HTML_PATH,
  JSON_PATH
};
