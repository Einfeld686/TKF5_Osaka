const path = require('path');
const { chromium } = require('playwright');
const { generatePreview, OUTPUT_DIR } = require('./ux_preview');

const CAPTURE_PATH = path.join(OUTPUT_DIR, 'setup-ui.png');

async function capturePreview() {
  const { htmlPath } = generatePreview({ openPreview: false });

  const browser = await chromium.launch({ headless: true });
  try {
    const page = await browser.newPage({ viewport: { width: 1720, height: 1280 } });
    await page.goto(`file://${htmlPath}`);
    await page.waitForTimeout(300);
    await page.screenshot({ path: CAPTURE_PATH, fullPage: true });
  } finally {
    await browser.close();
  }

  console.log(`[ux:capture] PNG: ${CAPTURE_PATH}`);
  return CAPTURE_PATH;
}

if (require.main === module) {
  capturePreview().catch((err) => {
    console.error('[ux:capture] failed:', err.message);
    process.exit(1);
  });
}

module.exports = {
  capturePreview,
  CAPTURE_PATH
};
