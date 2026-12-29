const { contextBridge, ipcRenderer } = require('electron');

// Minimal bridge: lets the page ask the main process to re-focus the window.
// Needed because, on Windows, inputs stop receiving keyboard input after a
// native alert()/confirm() dialog closes (Electron focus bug).
contextBridge.exposeInMainWorld('stackpilotDesktop', {
  refocus: () => ipcRenderer.send('desktop:refocus'),
  // 그 기록부의 창이 이미 떠 있으면 앞으로 가져오고 true (새 창을 열지 않고, 창의 내용도 건드리지 않는다)
  focusSheetWindow: (name) => ipcRenderer.sendSync('desktop:focus-sheet-window', String(name || '')),
  // 화면의 창 닫기 버튼도 X 버튼과 같은 닫기 경로(저장 확인 포함)를 쓰게 한다
  closeWindow: () => ipcRenderer.send('desktop:close-window'),
  // blob 다운로드는 Electron이 파일 이름을 못 받는 경우가 있어 화면에서 지정한 이름을 전달
  noteDownloadName: (name) => ipcRenderer.send('desktop:download-name', String(name || '')),
  // 엑셀 저장 시 파일을 넣을 묶음 폴더 이름(날짜_사업장명_#배출구)
  noteDownloadFolder: (name) => ipcRenderer.send('desktop:download-folder', String(name || '')),
  // 기상청 도시별관측 자료 (tm: 'YYYY.MM.DD.HH:00', 한국 시각)
  fetchWeather: (tm) => ipcRenderer.invoke('desktop:fetch-weather', String(tm || '')),
  // 엑셀 저장 위치: 지금 위치 보기, 폴더 고르기, 다운로드 폴더로 되돌리기
  getExportBase: () => ipcRenderer.invoke('desktop:get-export-base'),
  chooseExportBase: () => ipcRenderer.invoke('desktop:choose-export-base'),
  resetExportBase: () => ipcRenderer.invoke('desktop:reset-export-base'),
  // 여러 건을 한 번에 추출: 저장할 폴더를 한 번만 묻는다 (고른 폴더 경로, 취소하면 빈 글자). 끝나면 알린다
  beginExportBatch: (count) => ipcRenderer.invoke('desktop:begin-export-batch', Number(count) || 1),
  endExportBatch: () => ipcRenderer.send('desktop:end-export-batch'),
  // 업데이트 창의 "지금 업데이트": 할 수 있는지(윈도우 휴대용 exe), 새 exe 받아 바꾸기, 받는 중 진행 알림
  canSelfUpdate: () => ipcRenderer.invoke('desktop:can-self-update'),
  selfUpdate: (options) => ipcRenderer.invoke('desktop:self-update', options || {}),
  onSelfUpdateProgress: (callback) => {
    const listener = (event, progress) => callback(progress);
    ipcRenderer.on('desktop:self-update-progress', listener);
    return () => ipcRenderer.removeListener('desktop:self-update-progress', listener);
  },
  // 기상청 장소 검색과 동네 현재 날씨
  searchPlaces: (query) => ipcRenderer.invoke('desktop:search-places', String(query || '')),
  fetchLocalWeather: (dongCode) => ipcRenderer.invoke('desktop:fetch-local-weather', String(dongCode || '')),
});
