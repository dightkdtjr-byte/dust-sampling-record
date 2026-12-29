const { ipcRenderer } = require('electron');
ipcRenderer.on('lv-ask', (e, t, v) => { document.getElementById('t').textContent = t; const i = document.getElementById('v'); i.value = v; i.focus(); const n = v.lastIndexOf('.'); i.setSelectionRange(0, n > 0 ? n : v.length); });
window.addEventListener('DOMContentLoaded', () => { document.getElementById('f').addEventListener('submit', e => { e.preventDefault(); ipcRenderer.send('lv-answer', document.getElementById('v').value); });
  document.getElementById('c').addEventListener('click', () => ipcRenderer.send('lv-answer', null)); document.addEventListener('keydown', e => { if (e.key === 'Escape') ipcRenderer.send('lv-answer', null); }); });
