/**
 * build_scripts/pack_python.js
 *
 * Step 1 of the full build:
 *   - Installs Python dependencies into a venv
 *   - Runs PyInstaller to produce python_backend/dist/server/
 *
 * Called by:  npm run pack:backend
 * Full build: npm run dist   (runs this, then electron-builder)
 */

const { execSync } = require('child_process');
const path         = require('path');
const fs           = require('fs');
const os           = require('os');

const ROOT       = path.resolve(__dirname, '..');
const PY_DIR     = path.join(ROOT, 'python_backend');
const DIST_DIR   = path.join(PY_DIR, 'dist', 'server');
const isWin      = os.platform() === 'win32';
const VENV_DIR   = path.join(PY_DIR, '.venv');
const PYTHON     = isWin
  ? path.join(VENV_DIR, 'Scripts', 'python.exe')
  : path.join(VENV_DIR, 'bin', 'python');

function run(cmd, cwd = ROOT) {
  console.log(`\n> ${cmd}`);
  execSync(cmd, { stdio: 'inherit', cwd });
}

// ── 1. Create virtual environment ──────────────────────────────────────────
if (!fs.existsSync(VENV_DIR)) {
  console.log('\n📦 Creating Python virtual environment…');
  run(`python -m venv "${VENV_DIR}"`);
}

// ── 2. Install dependencies ────────────────────────────────────────────────
console.log('\n📦 Installing Python dependencies…');
run(`"${PYTHON}" -m pip install --upgrade pip`);
run(`"${PYTHON}" -m pip install -r requirements.txt pyinstaller`, PY_DIR);

// ── 3. Run PyInstaller ─────────────────────────────────────────────────────
console.log('\n🔨 Running PyInstaller…');
if (fs.existsSync(DIST_DIR)) {
  fs.rmSync(DIST_DIR, { recursive: true });
}
run(`"${PYTHON}" -m PyInstaller server.spec --distpath dist --workpath build --noconfirm`, PY_DIR);

// ── 4. Verify output ───────────────────────────────────────────────────────
const serverBin = path.join(DIST_DIR, isWin ? 'server.exe' : 'server');
if (!fs.existsSync(serverBin)) {
  console.error(`\n❌ PyInstaller output not found at: ${serverBin}`);
  process.exit(1);
}
console.log(`\n✅ Backend binary ready: ${serverBin}`);
console.log('   Size:', (fs.statSync(serverBin).size / 1024 / 1024).toFixed(1), 'MB');
