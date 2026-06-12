/**
 * Excel Consolidator — Electron Main Process
 *
 * Responsibilities:
 *   1. Find a free port and launch the bundled Python/Flask backend
 *   2. Create the BrowserWindow and load the local server URL
 *   3. Handle auto-updates via electron-updater
 *   4. Clean up the backend process on quit
 */

'use strict';

const { app, BrowserWindow, shell, dialog, ipcMain, Menu } = require('electron');
const { autoUpdater } = require('electron-updater');
const log             = require('electron-log');
const path            = require('path');
const { spawn }       = require('child_process');
const net             = require('net');
const http            = require('http');

// ─── Logging ──────────────────────────────────────────────────────────────────
autoUpdater.logger        = log;
autoUpdater.logger.transports.file.level = 'info';
log.info('App starting…');

// ─── Globals ──────────────────────────────────────────────────────────────────
let mainWindow   = null;
let backendProc  = null;
let backendPort  = null;
const isDev      = !app.isPackaged;

// ─── Helpers ──────────────────────────────────────────────────────────────────

/** Find a free TCP port (avoids hardcoded 5000 being taken). */
function getFreePort() {
  return new Promise((resolve, reject) => {
    const srv = net.createServer();
    srv.listen(0, '127.0.0.1', () => {
      const { port } = srv.address();
      srv.close(() => resolve(port));
    });
    srv.on('error', reject);
  });
}

/** Poll until Flask responds or timeout. */
function waitForServer(port, timeout = 30000) {
  return new Promise((resolve, reject) => {
    const start    = Date.now();
    const interval = setInterval(() => {
      if (Date.now() - start > timeout) {
        clearInterval(interval);
        reject(new Error('Backend server did not start in time'));
        return;
      }
      http.get(`http://127.0.0.1:${port}/`, res => {
        if (res.statusCode < 500) { clearInterval(interval); resolve(); }
      }).on('error', () => { /* still starting */ });
    }, 300);
  });
}

/** Resolve path to the bundled Python server binary. */
function getServerPath() {
  if (isDev) {
    // In development: run app.py directly with the system Python
    return null;
  }
  // In production: PyInstaller one-folder bundle placed in extraResources/server/
  const base = process.resourcesPath;
  if (process.platform === 'win32') {
    return path.join(base, 'server', 'server.exe');
  }
  return path.join(base, 'server', 'server');
}

// ─── Backend Launcher ─────────────────────────────────────────────────────────
async function startBackend() {
  backendPort = await getFreePort();
  log.info(`Starting backend on port ${backendPort}`);

  let proc;

  if (isDev) {
    // Development: use system python
    const pyScript = path.join(__dirname, '..', 'python_backend', 'app.py');
    proc = spawn('python', [pyScript], {
      env:   { ...process.env, FLASK_PORT: String(backendPort), FLASK_ENV: 'production' },
      stdio: 'pipe',
    });
  } else {
    // Production: run the PyInstaller binary
    const serverBin = getServerPath();
    proc = spawn(serverBin, [], {
      env:   { ...process.env, FLASK_PORT: String(backendPort) },
      stdio: 'pipe',
    });
  }

  proc.stdout.on('data', d => log.info('[backend]', d.toString().trim()));
  proc.stderr.on('data', d => log.warn('[backend]', d.toString().trim()));
  proc.on('exit', (code, signal) => {
    log.info(`Backend exited: code=${code} signal=${signal}`);
    backendProc = null;
  });

  backendProc = proc;

  try {
    await waitForServer(backendPort);
    log.info('Backend ready');
  } catch (err) {
    log.error('Backend failed to start:', err);
    dialog.showErrorBox(
      'Startup Error',
      'The Excel Consolidator backend failed to start.\n\nPlease reinstall the application.\n\nDetails: ' + err.message
    );
    app.quit();
  }
}

// ─── Window ───────────────────────────────────────────────────────────────────
function createWindow() {
  mainWindow = new BrowserWindow({
    width:           1280,
    height:          820,
    minWidth:        900,
    minHeight:       600,
    title:           'Excel Consolidator',
    backgroundColor: '#F0F4F8',
    webPreferences: {
      preload:            path.join(__dirname, 'preload.js'),
      contextIsolation:   true,
      nodeIntegration:    false,
      devTools:           isDev,
    },
    // Show after content loads to avoid white flash
    show: false,
    // macOS traffic lights
    titleBarStyle: process.platform === 'darwin' ? 'hiddenInset' : 'default',
  });

  mainWindow.once('ready-to-show', () => mainWindow.show());

  mainWindow.loadURL(`http://127.0.0.1:${backendPort}/`);

  // Open external links in the default browser, not Electron
  mainWindow.webContents.setWindowOpenHandler(({ url }) => {
    shell.openExternal(url);
    return { action: 'deny' };
  });

  mainWindow.on('closed', () => { mainWindow = null; });

  if (isDev) {
    mainWindow.webContents.openDevTools({ mode: 'detach' });
  }
}

// ─── Application Menu ─────────────────────────────────────────────────────────
function buildMenu() {
  const template = [
    ...(process.platform === 'darwin' ? [{
      label: app.name,
      submenu: [
        { role: 'about' },
        { type: 'separator' },
        { role: 'services' },
        { type: 'separator' },
        { role: 'hide' }, { role: 'hideOthers' }, { role: 'unhide' },
        { type: 'separator' },
        { role: 'quit' },
      ],
    }] : []),
    {
      label: 'File',
      submenu: [
        {
          label:       'New Consolidation',
          accelerator: 'CmdOrCtrl+N',
          click:       () => mainWindow?.webContents.executeJavaScript('startOver()'),
        },
        { type: 'separator' },
        process.platform === 'darwin' ? { role: 'close' } : { role: 'quit' },
      ],
    },
    {
      label: 'Edit',
      submenu: [
        { role: 'undo' }, { role: 'redo' },
        { type: 'separator' },
        { role: 'cut' }, { role: 'copy' }, { role: 'paste' }, { role: 'selectAll' },
      ],
    },
    {
      label: 'View',
      submenu: [
        { role: 'reload' },
        { type: 'separator' },
        { role: 'resetZoom' }, { role: 'zoomIn' }, { role: 'zoomOut' },
        { type: 'separator' },
        { role: 'togglefullscreen' },
        ...(isDev ? [{ type: 'separator' }, { role: 'toggleDevTools' }] : []),
      ],
    },
    {
      label: 'Help',
      submenu: [
        {
          label: 'Check for Updates…',
          click: () => {
            autoUpdater.checkForUpdatesAndNotify();
            dialog.showMessageBox(mainWindow, {
              type:    'info',
              title:   'Update Check',
              message: 'Checking for updates…',
              detail:  'You will be notified if a new version is available.',
              buttons: ['OK'],
            });
          },
        },
        { type: 'separator' },
        {
          label: 'About Excel Consolidator',
          click: () => {
            dialog.showMessageBox(mainWindow, {
              type:    'info',
              title:   'About Excel Consolidator',
              message: `Excel Consolidator  v${app.getVersion()}`,
              detail:  'Merge multiple Excel and CSV files with formatting and formula preservation.\n\nBuilt with Electron + Python/Flask.',
              buttons: ['OK'],
            });
          },
        },
      ],
    },
  ];

  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}

// ─── Auto-Updater ─────────────────────────────────────────────────────────────
function setupAutoUpdater() {
  if (isDev) return; // Skip in development

  autoUpdater.checkForUpdatesAndNotify();

  // Check every 4 hours
  setInterval(() => autoUpdater.checkForUpdatesAndNotify(), 4 * 60 * 60 * 1000);

  autoUpdater.on('update-available', info => {
    log.info('Update available:', info.version);
    dialog.showMessageBox(mainWindow, {
      type:    'info',
      title:   'Update Available',
      message: `Excel Consolidator ${info.version} is available`,
      detail:  'Downloading update in the background. You will be prompted to restart when ready.',
      buttons: ['OK'],
    });
  });

  autoUpdater.on('update-downloaded', info => {
    log.info('Update downloaded:', info.version);
    dialog.showMessageBox(mainWindow, {
      type:      'info',
      title:     'Update Ready',
      message:   `Excel Consolidator ${info.version} is ready to install`,
      detail:    'Restart now to apply the update, or it will be installed next time you open the app.',
      buttons:   ['Restart Now', 'Later'],
      defaultId: 0,
    }).then(({ response }) => {
      if (response === 0) autoUpdater.quitAndInstall();
    });
  });

  autoUpdater.on('error', err => {
    log.error('Auto-updater error:', err);
  });
}

// ─── IPC Handlers ─────────────────────────────────────────────────────────────
ipcMain.handle('get-app-version', () => app.getVersion());
ipcMain.handle('get-platform',    () => process.platform);

// ─── App Lifecycle ────────────────────────────────────────────────────────────
app.whenReady().then(async () => {
  buildMenu();
  await startBackend();
  createWindow();
  setupAutoUpdater();

  app.on('activate', () => {
    // macOS: re-create window when dock icon is clicked
    if (BrowserWindow.getAllWindows().length === 0) createWindow();
  });
});

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit();
});

app.on('before-quit', () => {
  log.info('Quitting — stopping backend');
  if (backendProc) {
    backendProc.kill('SIGTERM');
    backendProc = null;
  }
});

// Prevent multiple instances
const gotLock = app.requestSingleInstanceLock();
if (!gotLock) {
  app.quit();
} else {
  app.on('second-instance', () => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
    }
  });
}
