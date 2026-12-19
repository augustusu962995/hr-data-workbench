const { contextBridge, ipcRenderer } = require('electron');

// webUtils 仅 Electron 29+ 提供；Win7 兼容版使用 Electron 22，需要回退到 File.path
let webUtils = null;
try { webUtils = require('electron').webUtils || null; } catch (_) { webUtils = null; }

function pathOfFile(file) {
  try {
    if (webUtils && typeof webUtils.getPathForFile === 'function') {
      const p = webUtils.getPathForFile(file);
      if (p) return p;
    }
  } catch (_) { /* 版本不支持则走回退 */ }
  try { return (file && file.path) || ''; } catch (_) { return ''; }
}

const invoker = name => (...args) => ipcRenderer.invoke(name, ...args);

contextBridge.exposeInMainWorld('api', {
  openFile: invoker('dialog:open'),
  saveFile: invoker('dialog:save'),
  attendanceCompare: invoker('attendance:compare'),
  attendanceDetectPeriod: invoker('attendance:detectPeriod'),
  attendanceExport: invoker('attendance:export'),
  attendanceExportAnnotated: invoker('attendance:exportAnnotated'),
  cloudDocCache: invoker('cache:cloudDoc'),
  cloudSync: invoker('cloud:sync'),
  salarySplit: invoker('salary:split'),
  openPath: invoker('shell:openPath'),
  onCloudSync: callback => ipcRenderer.on('cloud:sync', (_, data) => callback(data)),
  tableCompare: invoker('table:compare'),
  workbookCompare: invoker('workbook:compare'),
  workbookTextCompare: invoker('workbook:textCompare'),
  workbookExport: invoker('workbook:export'),
  tableExport: invoker('table:export'),
  siteCompare: invoker('site:compare'),
  siteExport: invoker('site:export'),
  siteExportCloudFix: invoker('site:exportCloudFix'),
  ocrRecognize: invoker('ocr:recognize'),
  ocrParseText: invoker('ocr:parseText'),
  funnelAnalyze: invoker('funnel:analyze'),
  funnelCompare: invoker('funnel:compare'),
  funnelList: invoker('funnel:list'),
  funnelLoad: invoker('funnel:load'),
  funnelSave: invoker('funnel:save'),
  funnelDelete: invoker('funnel:delete'),
  funnelExport: invoker('funnel:export'),
  funnelExportTsv: invoker('funnel:exportTsv'),
  funnelWebUrl: invoker('funnel:webUrl'),
  openExternal: invoker('shell:openExternal'),
  copyText: invoker('clipboard:write'),
  appInfo: invoker('app:info'),
  updateConfig: invoker('update:config'),
  updateCheck: invoker('update:check'),
  updateDownload: invoker('update:download'),
  updateInstall: invoker('update:install'),
  updateProgressSnapshot: invoker('update:progressSnapshot'),
  getPathForFile: file => pathOfFile(file),
  onOcrProgress: callback => ipcRenderer.on('ocr:progress', (_, data) => callback(data)),
  onTaskProgress: callback => ipcRenderer.on('task:progress', (_, data) => callback(data)),
  onUpdateProgress: callback => ipcRenderer.on('update:progress', (_, data) => callback(data)),
  onUpdateAvailable: callback => ipcRenderer.on('update:available', (_, data) => callback(data))
});
