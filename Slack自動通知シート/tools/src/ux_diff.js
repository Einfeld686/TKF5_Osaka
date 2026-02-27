const fs = require('fs');
const path = require('path');
const { PNG } = require('pngjs');
const pixelmatchModule = require('pixelmatch');
const { capturePreview, CAPTURE_PATH } = require('./ux_capture');
const { EXPECTED_MAX_DIFF_RATIO } = require('./ux_state');

const pixelmatch = pixelmatchModule.default || pixelmatchModule;
const BASELINE_PATH = path.join(__dirname, '../baseline/setup-ui.png');
const DIFF_PATH = path.join(__dirname, '../output/setup-ui.diff.png');

function readPng(filepath) {
  return PNG.sync.read(fs.readFileSync(filepath));
}

async function diffPreview() {
  const currentPath = await capturePreview();

  if (!fs.existsSync(BASELINE_PATH)) {
    throw new Error(`baseline がありません: ${BASELINE_PATH}`);
  }

  const expected = readPng(BASELINE_PATH);
  const actual = readPng(currentPath);

  if (expected.width !== actual.width || expected.height !== actual.height) {
    throw new Error(
      `画像サイズ不一致: baseline=${expected.width}x${expected.height}, actual=${actual.width}x${actual.height}`
    );
  }

  const diff = new PNG({ width: expected.width, height: expected.height });
  const mismatch = pixelmatch(
    expected.data,
    actual.data,
    diff.data,
    expected.width,
    expected.height,
    { threshold: 0.1 }
  );

  fs.writeFileSync(DIFF_PATH, PNG.sync.write(diff));

  const totalPixels = expected.width * expected.height;
  const diffRatio = mismatch / totalPixels;
  const pass = diffRatio < EXPECTED_MAX_DIFF_RATIO;

  console.log(`[ux:diff] baseline: ${BASELINE_PATH}`);
  console.log(`[ux:diff] actual:   ${CAPTURE_PATH}`);
  console.log(`[ux:diff] diff:     ${DIFF_PATH}`);
  console.log(`[ux:diff] ratio:    ${diffRatio.toFixed(6)} (threshold=${EXPECTED_MAX_DIFF_RATIO})`);

  if (!pass) {
    throw new Error(`視覚差分が閾値を超えました: ratio=${diffRatio}`);
  }

  return { diffRatio, mismatch, totalPixels };
}

if (require.main === module) {
  diffPreview().catch((err) => {
    console.error('[ux:diff] failed:', err.message);
    process.exit(1);
  });
}

module.exports = {
  diffPreview,
  BASELINE_PATH,
  DIFF_PATH
};
