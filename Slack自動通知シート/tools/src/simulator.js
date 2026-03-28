const fs = require('fs');
const path = require('path');
const vm = require('vm');
const { printHeader, printLog } = require('./display');
require('./mock-gas'); // GAS環境モックのロード

// プロジェクトルート
const ROOT_DIR = path.join(__dirname, '../../');

// GASファイルのロード順序
const GAS_FILES = [
    'constants.gs',
    'utils.gs',
    'members.gs',
    'config_repo.gs',
    'slack.gs',
    'queue.gs',
    'handle_edit.gs',
    'triggers.gs'
];

// GASコードをグローバルコンテキストにロード
function loadGasFiles() {
    printLog('System', 'Loading GAS files...');
    GAS_FILES.forEach(file => {
        const filePath = path.join(ROOT_DIR, file);
        if (fs.existsSync(filePath)) {
            const code = fs.readFileSync(filePath, 'utf8');
            vm.runInThisContext(code);
            // printLog('System', `Loaded ${file}`);
        } else {
            console.error(`File not found: ${filePath}`);
        }
    });
    printLog('System', 'All files loaded successfully.');
}

// シミュレーション実行
async function run() {
    const mode = process.argv[2];

    loadGasFiles();

    // Patch: Missing notifyUser_ function
    global.notifyUser_ = (msg, type) => {
        const color = type === 'ERROR' ? 'red' : (type === 'WARN' ? 'yellow' : 'cyan');
        printLog('Notify', `[${type}] ${msg}`);
    };

    switch (mode) {
        case 'nightly':
            printHeader('🌙 夜間スキャンシミュレーション');
            await runNightlySim();
            break;
        case 'morning':
            printHeader('☀️ 朝の送信シミュレーション');
            await runMorningSim();
            break;
        default:
            console.log('Usage: node src/simulator.js [nightly|morning]');
    }
}
// 1. 夜間スキャンシミュレーション
async function runNightlySim() {
    printLog('Sim', 'Running nightlyScanAndQueue()...');
    try {
        nightlyScanAndQueue();
    } catch (err) {
        console.error(err);
    }
}

// 2. 朝送信シミュレーション
async function runMorningSim() {
    printLog('Sim', 'Running morningDispatch()...');
    try {
        // QueueにあるPENDINGを送信
        morningDispatch();
    } catch (err) {
        console.error(err);
    }
}

// 実行
run();
