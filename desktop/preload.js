// preload：把浏览器 localStorage 换成磁盘存储（对页面透明，app.js 一行不改）
const { ipcRenderer } = require('electron')

const cache = new Map()

function diskGet(key) {
  if (cache.has(key)) return cache.get(key)
  const v = ipcRenderer.sendSync('store-get', key)
  if (v !== null && v !== undefined) cache.set(key, v)
  return v
}

const diskStorage = {
  getItem(key) {
    const v = diskGet(String(key))
    return v === undefined || v === null ? null : v
  },
  setItem(key, value) {
    key = String(key)
    value = String(value)
    cache.set(key, value)
    ipcRenderer.send('store-set', key, value)
  },
  removeItem(key) {
    key = String(key)
    cache.delete(key)
    ipcRenderer.send('store-del', key)
  },
  clear() {
    cache.clear()
    const keys = ipcRenderer.sendSync('store-keys') || []
    keys.forEach(k => ipcRenderer.send('store-del', k))
  },
  key(i) {
    const keys = ipcRenderer.sendSync('store-keys') || []
    return keys[i] || null
  },
  get length() {
    return (ipcRenderer.sendSync('store-keys') || []).length
  }
}

// 覆盖 window.localStorage（必须在页面脚本之前生效）
try {
  Object.defineProperty(window, 'localStorage', {
    value: diskStorage,
    configurable: true,
    writable: true
  })
} catch (e) {
  try { window.localStorage = diskStorage } catch (_) { console.error('localStorage 覆盖失败', e) }
}

// ---------- 错误上报（只写日志文件，不弹窗打扰） ----------
const _seenErr = new Set()
function reportErr(kind, msg, stack, src) {
  try {
    const key = kind + '|' + String(msg).slice(0, 120)
    if (_seenErr.has(key)) return
    _seenErr.add(key)
    ipcRenderer.send('log-append', JSON.stringify({
      t: new Date().toISOString(), kind, msg: String(msg).slice(0, 300),
      src: String(src || '').slice(0, 200), stack: String(stack || '').slice(0, 1200)
    }))
  } catch (_) {}
}
window.addEventListener('error', (e) => {
  reportErr('error', (e && e.message) || 'unknown', e && e.error && e.error.stack, e && e.filename)
})
window.addEventListener('unhandledrejection', (e) => {
  const r = e && e.reason
  reportErr('promise', (r && r.message) || r || 'unknown', r && r.stack)
})

// ---------- 界面热更新：菜单里「导入新版界面」 ----------
ipcRenderer.on('menu-import-ui', async () => {
  try {
    const r = await ipcRenderer.invoke('import-ui')
    if (r && r.ok) { ipcRenderer.invoke('reload-ui') }
  } catch (_) {}
})

// ---------- 桌面专属能力（数据关联 / 本地文件夹·文件同步） ----------
window.desktopAPI = {
  isDesktop: true,
  pickFolder: () => ipcRenderer.invoke('pick-folder'),
  pickFile: () => ipcRenderer.invoke('pick-file'),
  watchFolder: (linkId, folder) => ipcRenderer.invoke('watch-folder', linkId, folder),
  watchFile: (linkId, file) => ipcRenderer.invoke('watch-file', linkId, file),
  unwatch: (linkId) => ipcRenderer.invoke('unwatch', linkId),
  readFile: (p) => ipcRenderer.invoke('read-file', p),
  restoreLinks: () => ipcRenderer.invoke('restore-links'),
  openDataDir: () => ipcRenderer.invoke('open-data-dir'),
  onLinkEvent: (cb) => { ipcRenderer.on('link-event', (_e, d) => cb(d)) },
  onLinkError: (cb) => { ipcRenderer.on('link-error', (_e, d) => cb(d)) },
  uiInfo: () => ipcRenderer.invoke('ui-info'),
  importUI: () => ipcRenderer.invoke('import-ui'),
  resetUI: () => ipcRenderer.invoke('reset-ui'),
  reloadUI: () => ipcRenderer.invoke('reload-ui'),
  logTail: (n) => ipcRenderer.invoke('log-tail', n || 80),
  logOpen: () => ipcRenderer.invoke('log-open'),
}
