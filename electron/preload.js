/**
 * Preload script — runs in a privileged context before the renderer.
 * Exposes a safe, minimal API to the web UI via contextBridge.
 * Node/Electron APIs are NEVER directly accessible in the renderer.
 */

'use strict';

const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('electronAPI', {
  /** App version string, e.g. "1.0.0" */
  getVersion:  () => ipcRenderer.invoke('get-app-version'),

  /** Platform string: "win32" | "darwin" | "linux" */
  getPlatform: () => ipcRenderer.invoke('get-platform'),
});
