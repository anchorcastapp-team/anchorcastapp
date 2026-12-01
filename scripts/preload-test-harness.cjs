'use strict';
// Execute the shipped preload with a controlled Electron IPC boundary.
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const { EventEmitter } = require('node:events');
const root = path.resolve(__dirname, '..');

function loadPreload(relativePath) {
  const calls = [], ipcRenderer = new EventEmitter();
  let api;
  ipcRenderer.invoke = async (...args) => { calls.push(args); return { success: true }; };
  ipcRenderer.send = (...args) => { calls.push(args); };
  ipcRenderer.sendSync = channel => {
    if (channel !== 'get-app-version') throw Error('Unexpected synchronous IPC: ' + channel);
    return JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8')).version;
  };
  const electron = {
    ipcRenderer,
    contextBridge: {
      exposeInMainWorld(name, value) {
        if (name !== 'electronAPI' || api) throw Error('Unexpected preload exposure');
        api = value;
      },
    },
  };
  vm.runInNewContext(fs.readFileSync(path.join(root, relativePath), 'utf8'), {
    require(name) {
      if (name !== 'electron') throw Error('Unexpected preload dependency: ' + name);
      return electron;
    },
    process: { platform: process.platform },
  }, { filename: relativePath });
  if (!api) throw Error('The preload did not expose the application API');
  return { api, calls, ipcRenderer };
}

module.exports = { loadPreload };
