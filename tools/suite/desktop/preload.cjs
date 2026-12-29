// 화면(안의 틀까지)에 prompt() 를 돌려줌. 다른 기능은 내주지 않음
const { contextBridge, ipcRenderer } = require('electron');
contextBridge.executeInMainWorld({ func: ask => { window.prompt = (t, v) => ask(t === undefined ? '' : String(t), v === undefined || v === null ? '' : String(v)); }, args: [(t, v) => ipcRenderer.sendSync('lv-prompt', t, v)] });
