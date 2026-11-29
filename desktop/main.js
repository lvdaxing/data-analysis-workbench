// 物流数据工作台 · Electron 主进程
// 职责：创建窗口 / 磁盘键值存储（替代浏览器 localStorage）/ 本地文件夹·文件监听
const { app, BrowserWindow, ipcMain, dialog, shell, Menu } = require('electron')
const path = require('path')
const fs = require('fs')
const chokidar = require('chokidar')

let win = null
const watchers = new Map()   // linkId -> chokidar watcher
const fileWatchers = new Map() // linkId -> chokidar watcher(单文件)

const DATA_EXT = ['.xlsx', '.xls', '.csv', '.txt', '.tsv', '.json']
const isDataFile = (p) => {
  const base = path.basename(p)
  if (base.startsWith('~$') || base.startsWith('.') || base.endsWith('.tmp') || base.endsWith('.crdownload')) return false
  return DATA_EXT.indexOf(path.extname(p).toLowerCase()) >= 0
}

// ---------- 关联记录（重启后自动恢复监听） ----------
const linksFile = () => path.join(app.getPath('userData'), 'links.json')
function readLinks() {
  try { return JSON.parse(fs.readFileSync(linksFile(), 'utf8')) } catch (_) { return { folders: [], files: [] } }
}
function writeLinks(obj) {
  try { fs.writeFileSync(linksFile(), JSON.stringify(obj, null, 2)) } catch (e) { console.error('[links] 写入失败', e.message) }
}
function upsertLink(kind, linkId, target) {
  const L = readLinks()
  const arr = kind === 'folder' ? L.folders : L.files
  const i = arr.findIndex(x => x.linkId === linkId)
  const item = { linkId, path: target }
  if (i >= 0) arr[i] = item; else arr.push(item)
  writeLinks(L)
}
function dropLink(linkId) {
  const L = readLinks()
  L.folders = L.folders.filter(x => x.linkId !== linkId)
  L.files = L.files.filter(x => x.linkId !== linkId)
  writeLinks(L)
}

// ---------- 界面热更新：优先加载用户目录里的 index.html ----------
const uiDir = () => {
  const d = path.join(app.getPath('userData'), 'app')
  if (!fs.existsSync(d)) fs.mkdirSync(d, { recursive: true })
  return d
}
const uiPath = () => path.join(uiDir(), 'index.html')
const uiBuiltin = () => path.join(__dirname, 'index.html')
const uiActive = () => (fs.existsSync(uiPath()) ? uiPath() : uiBuiltin())

// 外部界面文件是否完整：体积够大、结尾有 </html>、含应用骨架标记
function uiValid(p) {
  try {
    const st = fs.statSync(p)
    if (st.size < 900 * 1024) return { ok: false, why: '文件不完整（体积 ' + Math.round(st.size / 1024) + 'KB）' }
    const tail = fs.readFileSync(p, 'utf8').slice(-600)
    if (!tail.includes('</html>')) return { ok: false, why: '文件不完整（结尾缺失）' }
    const head = fs.readFileSync(p, 'utf8').slice(0, 4000)
    if (!head.includes('<html') && !head.includes('<script')) return { ok: false, why: '不是工作台界面文件' }
    return { ok: true }
  } catch (e) { return { ok: false, why: e.message } }
}

// 判定外部界面坏了就退回内置，并把坏文件改名留证
function dropBadUi(reason) {
  try {
    appendLog(JSON.stringify({ t: new Date().toISOString(), kind: 'ui-fallback', msg: reason }))
    if (fs.existsSync(uiPath())) fs.renameSync(uiPath(), uiPath() + '.bad')
  } catch (_) {}
}

// ---------- 错误日志 ----------
const logPath = () => {
  const d = path.join(app.getPath('userData'), 'logs')
  if (!fs.existsSync(d)) fs.mkdirSync(d, { recursive: true })
  return path.join(d, 'error.log')
}
let logLines = 0
function appendLog(line) {
  try {
    const f = logPath()
    if (fs.existsSync(f) && fs.statSync(f).size > 2 * 1024 * 1024) {
      fs.renameSync(f, f + '.old')
      logLines = 0
    }
    fs.appendFileSync(f, line + '\n')
    logLines++
  } catch (_) {}
}

// ---------- 磁盘存储：每个 key 一个文件，突破浏览器 5MB 限制 ----------
const storeDir = () => {
  const dir = path.join(app.getPath('userData'), 'store')
  if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true })
  return dir
}
const keyFile = (k) => path.join(storeDir(), encodeURIComponent(k).replace(/[^A-Za-z0-9._-]/g, '_') + '.json')

const pending = new Map()      // key -> 最新值（等待落盘）
let flushTimer = null

function flushToDisk() {
  flushTimer = null
  for (const [k, v] of pending) {
    const f = keyFile(k)
    const tmp = f + '.tmp'
    try {
      fs.writeFileSync(tmp, v)
      fs.renameSync(tmp, f)
    } catch (e) {
      console.error('[store] 写入失败', k, e.message)
    }
  }
  pending.clear()
}

function scheduleFlush() {
  if (flushTimer) return
  flushTimer = setTimeout(flushToDisk, 400)
}

// ---------- 监听实现 ----------
function statOf(p) {
  try { const s = fs.statSync(p); return { mtime: s.mtimeMs, size: s.size, name: path.basename(p) } } catch (_) { return { mtime: 0, size: 0, name: path.basename(p) } }
}

function scanFolder(folder) {
  const out = []
  const walk = (dir, depth) => {
    if (depth > 2) return
    let names = []
    try { names = fs.readdirSync(dir) } catch (_) { return }
    names.forEach(n => {
      const p = path.join(dir, n)
      let st = null
      try { st = fs.statSync(p) } catch (_) { return }
      if (st.isDirectory()) { walk(p, depth + 1); return }
      if (!isDataFile(p)) return
      out.push(Object.assign({ path: p, rel: path.relative(folder, p) }, statOf(p)))
    })
  }
  walk(folder, 0)
  return out
}

function watchFolder(linkId, folder) {
  if (watchers.has(linkId)) { try { watchers.get(linkId).close() } catch (_) {} watchers.delete(linkId) }
  const w = chokidar.watch(folder, {
    ignored: /(^|[\/\\])\..|~\$|~$|\.tmp$|\.crdownload$/,
    persistent: true,
    ignoreInitial: true,
    depth: 2,
    awaitWriteFinish: { stabilityThreshold: 1500, pollInterval: 200 }
  })
  const send = (evt) => (p) => {
    if (!isDataFile(p)) return
    if (!win) return
    win.webContents.send('link-event', Object.assign({ linkId, kind: 'folder', evt }, statOf(p), { path: p }))
  }
  w.on('add', send('add'))
  w.on('change', send('change'))
  w.on('unlink', send('unlink'))
  w.on('error', (e) => { if (win) win.webContents.send('link-error', { linkId, msg: String(e && e.message || e) }) })
  watchers.set(linkId, w)
  upsertLink('folder', linkId, folder)
  return w
}

function watchFile(linkId, file) {
  if (fileWatchers.has(linkId)) { try { fileWatchers.get(linkId).close() } catch (_) {} fileWatchers.delete(linkId) }
  const w = chokidar.watch(file, { persistent: true, ignoreInitial: true, awaitWriteFinish: { stabilityThreshold: 1500, pollInterval: 200 } })
  const send = (evt) => () => { if (win) win.webContents.send('link-event', Object.assign({ linkId, kind: 'file', evt }, statOf(file), { path: file })) }
  w.on('add', send('add'))
  w.on('change', send('change'))
  w.on('unlink', send('unlink'))
  fileWatchers.set(linkId, w)
  upsertLink('file', linkId, file)
  return w
}

function stopWatch(linkId) {
  if (watchers.has(linkId)) { try { watchers.get(linkId).close() } catch (_) {} watchers.delete(linkId) }
  if (fileWatchers.has(linkId)) { try { fileWatchers.get(linkId).close() } catch (_) {} fileWatchers.delete(linkId) }
  dropLink(linkId)
}

app.whenReady().then(() => {
  // 存储读写通道
  ipcMain.on('store-get', (e, key) => {
    try {
      if (pending.has(key)) return e.returnValue = pending.get(key)
      const f = keyFile(key)
      e.returnValue = fs.existsSync(f) ? fs.readFileSync(f, 'utf8') : null
    } catch (err) {
      e.returnValue = null
    }
  })
  ipcMain.on('store-set', (e, key, val) => {
    pending.set(key, String(val))
    scheduleFlush()
    e.returnValue = true
  })
  ipcMain.on('store-del', (e, key) => {
    pending.delete(key)
    try { fs.unlinkSync(keyFile(key)) } catch (_) {}
    e.returnValue = true
  })
  ipcMain.on('store-keys', (e) => {
    try {
      const names = fs.readdirSync(storeDir()).filter(n => n.endsWith('.json')).map(n => decodeURIComponent(n.replace(/\.json$/, '')))
      e.returnValue = names
    } catch (_) { e.returnValue = [] }
  })

  // 选择文件夹（只返回路径，监听由页面决定）
  ipcMain.handle('pick-folder', async () => {
    const r = await dialog.showOpenDialog(win, {
      title: '选择要同步的文件夹',
      properties: ['openDirectory']
    })
    if (r.canceled || !r.filePaths.length) return null
    return r.filePaths[0]
  })

  // 选择文件（可多选）
  ipcMain.handle('pick-file', async () => {
    const r = await dialog.showOpenDialog(win, {
      title: '选择要关联的数据文件',
      properties: ['openFile', 'multiSelections'],
      filters: [{ name: '数据文件', extensions: ['xlsx', 'xls', 'csv', 'txt', 'tsv', 'json'] }]
    })
    if (r.canceled || !r.filePaths.length) return null
    return r.filePaths
  })

  // 开始监听文件夹：返回现有文件清单（页面用它做首轮导入）
  ipcMain.handle('watch-folder', (e, linkId, folder) => {
    if (!folder || !fs.existsSync(folder)) return { error: '文件夹不存在', files: [] }
    watchFolder(linkId, folder)
    return { files: scanFolder(folder) }
  })

  ipcMain.handle('watch-file', (e, linkId, file) => {
    if (!file || !fs.existsSync(file)) return { error: '文件不存在' }
    watchFile(linkId, file)
    return { ok: true, file: Object.assign({ path: file }, statOf(file)) }
  })

  ipcMain.handle('unwatch', (e, linkId) => { stopWatch(linkId); return true })

  // 读文件内容（base64，页面用 XLSX / CSV 解析）
  ipcMain.handle('read-file', async (e, filePath) => {
    try {
      const buf = await fs.promises.readFile(filePath)
      return { ok: true, name: path.basename(filePath), base64: buf.toString('base64'), size: buf.length, mtime: statOf(filePath).mtime }
    } catch (err) { return { ok: false, error: err.message } }
  })

  // 重启后恢复监听
  ipcMain.handle('restore-links', () => {
    const L = readLinks()
    const ok = []
    ;(L.folders || []).forEach(x => {
      if (fs.existsSync(x.path)) { watchFolder(x.linkId, x.path); ok.push({ linkId: x.linkId, kind: 'folder', path: x.path, files: scanFolder(x.path) }) }
    })
    ;(L.files || []).forEach(x => {
      if (fs.existsSync(x.path)) { watchFile(x.linkId, x.path); ok.push({ linkId: x.linkId, kind: 'file', path: x.path, files: [Object.assign({ path: x.path }, statOf(x.path))] }) }
    })
    return ok
  })

  ipcMain.handle('open-data-dir', () => {
    shell.openPath(app.getPath('userData'))
  })

  // 界面热更新：导入新版 index.html（无需重新安装）
  ipcMain.handle('ui-info', () => ({ override: fs.existsSync(uiPath()), builtin: uiBuiltin(), active: uiActive() }))

  ipcMain.handle('import-ui', async () => {
    const r = await dialog.showOpenDialog(win, {
      title: '选择新的界面文件（.html）',
      properties: ['openFile'],
      filters: [{ name: '界面文件', extensions: ['html', 'htm'] }]
    })
    if (r.canceled || !r.filePaths.length) return { ok: false, canceled: true }
    const src = r.filePaths[0]
    try {
      const chk = uiValid(src)
      if (!chk.ok) return { ok: false, error: '界面文件有问题：' + chk.why + '，请重新下载后再导入' }
      fs.copyFileSync(src, uiPath())
      return { ok: true, path: uiPath() }
    } catch (e) { return { ok: false, error: e.message } }
  })

  ipcMain.handle('reset-ui', () => {
    try { fs.unlinkSync(uiPath()) } catch (_) {}
    return { ok: true }
  })

  ipcMain.handle('reload-ui', () => { win.loadFile(fs.existsSync(uiPath()) ? uiPath() : uiBuiltin()); return true })

  // 错误日志
  ipcMain.on('log-append', (e, line) => { if (line) appendLog(String(line).slice(0, 4000)) })
  ipcMain.handle('log-open', () => { const f = logPath(); if (!fs.existsSync(f)) fs.writeFileSync(f, ''); return f })
  ipcMain.handle('log-tail', (e, n) => {
    try {
      const f = logPath()
      if (!fs.existsSync(f)) return ''
      const all = fs.readFileSync(f, 'utf8').split('\n')
      return all.slice(-(n || 80)).join('\n')
    } catch (_) { return '' }
  })

  process.on('uncaughtException', (err) => { try { appendLog(JSON.stringify({ t: new Date().toISOString(), kind: 'main-error', msg: err.message, stack: err.stack })) } catch (_) {} })
process.on('unhandledRejection', (err) => { try { appendLog(JSON.stringify({ t: new Date().toISOString(), kind: 'main-reject', msg: String(err) })) } catch (_) {} })

createWindow()
})

function createWindow() {
  win = new BrowserWindow({
    width: 1440,
    height: 920,
    minWidth: 1100,
    minHeight: 700,
    title: '物流数据工作台',
    show: false,
    backgroundColor: '#ffffff',
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: false,     // 需要直接接管 window.localStorage
      nodeIntegration: false,
      spellcheck: false
    }
  })

  win.once('ready-to-show', () => win.show())

  // 白屏兜底：外部界面加载或渲染失败，自动退回内置界面
  let healed = false
  const heal = (reason) => {
    if (healed) return
    if (!fs.existsSync(uiPath())) return
    healed = true
    dropBadUi(reason)
    try { win.loadFile(uiActive()) } catch (_) {}
  }
  win.webContents.on('did-fail-load', (e, code, desc) => { heal('did-fail-load ' + code + ' ' + desc) })
  win.webContents.on('render-process-gone', (e, d) => { heal('render-process-gone ' + (d && d.reason)) })
  win.webContents.on('did-finish-load', async () => {
    if (!fs.existsSync(uiPath())) return
    try {
      const t = await win.webContents.executeJavaScript('(document.body && document.body.innerText || "").length', true)
      if (t < 120) heal('渲染内容为空（' + t + ' 字符），判定为白屏')
    } catch (_) { heal('渲染检查失败') }
  })
  // 外部界面文件不合格则忽略，直接用内置
  if (fs.existsSync(uiPath())) {
    const chk = uiValid(uiPath())
    if (!chk.ok) dropBadUi('启动校验未通过：' + chk.why)
  }
  win.loadFile(uiActive())

  // 关闭前把未落盘数据写完
  win.on('close', () => { if (flushTimer) { clearTimeout(flushTimer); flushToDisk() } })

  // 极简菜单（保留刷新与开发者工具，去掉默认冗余项）
  Menu.setApplicationMenu(Menu.buildFromTemplate([
    {
      label: '功能',
      submenu: [
        { label: '刷新界面（改完直接生效）', accelerator: 'CmdOrCtrl+R', click: () => win.reload() },
        { label: '导入新版界面（免安装）', click: () => win.webContents.send('menu-import-ui') },
        { label: '恢复内置界面', click: () => { try { fs.unlinkSync(uiPath()) } catch (_) {} win.loadFile(uiBuiltin()) } },
        { type: 'separator' },
        { label: '查看错误日志', click: () => { const f = logPath(); if (!fs.existsSync(f)) fs.writeFileSync(f, ''); shell.openPath(f) } },
        { label: '打开数据目录', click: () => shell.openPath(app.getPath('userData')) },
        { type: 'separator' },
        { label: '退出', role: 'quit' }
      ]
    }
  ]))
}

app.on('window-all-closed', () => {
  watchers.forEach(w => { try { w.close() } catch (_) {} })
  fileWatchers.forEach(w => { try { w.close() } catch (_) {} })
  if (process.platform !== 'darwin') app.quit()
})
