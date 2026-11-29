# 物流数据工作台

面向物流成本/结算分析的本地数据分析工作台。网页版是单文件应用，桌面版（Electron）把数据存到本机磁盘，可承载几十万行，并支持关联本地文件夹做实时同步与自动清洗。

## 目录结构

```
app/                源码（切分版）
  index.html        页面骨架
  style.css         样式
  app.js            主逻辑（表格、数据池、清洗、画布、报表等）
  feat_*.js         分模块扩展（transforms / reshape / output / biz）
  lib/xlsx.full.min.js
  build.py          把切分源码合成单文件
dist/index.html     构建产物（约 1.6MB 单文件，可直接双击用）
desktop/            Electron 桌面壳
  main.js           主进程：磁盘存储、文件夹监听、界面热更新、错误日志
  preload.js        本地存储接管 + 桌面能力桥接
  package.json      electron / electron-builder 配置
  installer.nsi     NSIS 安装包脚本
docs/               需求清单、走查报告、缺口清单
预览_*.png          各功能页面截图
index_before_*_backup.html  历史备份（早期单文件版）
```

## 构建

```bash
cd app && python3 build.py        # 输出 dist/index.html
```

## 桌面版打包

```bash
cp dist/index.html desktop/index.html     # 单文件产物拷进桌面壳
cd desktop && npm install
npx electron-builder --win dir            # 免安装目录
npx electron-builder --win nsis           # 安装包（Linux 交叉编译需 nsis 工具链）
```

安装包输出在 `desktop/release/物流数据工作台_安装包_x.y.z.exe`。

## 桌面版关键设计

- **数据落盘**：`preload.js` 把 `window.localStorage` 换成磁盘实现，`app.js` 完全不用改；每个 key 一个文件，写在 `%APPDATA%\物流数据工作台\store\`，写入 400ms 去抖 + tmp→rename，突破浏览器 5MB 限制（实测 28MB 单表正常）。
- **文件夹关联**：`main.js` 用 chokidar 监听关联的文件夹/文件，变更事件推给页面，页面解析后原地更新数据池，并按绑定的清洗方案自动清洗。
- **界面热更新**：启动时优先加载 `%APPDATA%\物流数据工作台\app\index.html`，存在即用它，否则用内置界面。菜单「功能 → 导入新版界面」选一个 html 后自动刷新，改功能不用重装；「恢复内置界面」可回滚。
- **错误日志**：页面未捕获异常与 Promise 异常写入 `%APPDATA%\物流数据工作台\logs\error.log`，菜单可直接打开。

## 数据位置

- 业务数据：`%APPDATA%\物流数据工作台\store\`
- 关联来源记录：`%APPDATA%\物流数据工作台\links.json`
- 错误日志：`%APPDATA%\物流数据工作台\logs\error.log`

覆盖安装、导入新版界面都不会动这些目录。

## 版本

- 1.0.1 弹窗输入修复（自动聚焦、回车保存、替换原生 prompt）
- 1.0.2 数据关联（文件夹/文件监听、入池、自动清洗接管、数据池批量删除）
- 1.0.3 数据源页改造（真实统计、待入池列表、清空历史索引）
- 1.0.4 免安装热更新（外部界面包）、错误日志落盘、同步提示合并防刷屏
- 1.0.5 白屏自愈：外部界面包完整性校验（体积/结尾/骨架标记），启动时不合格即忽略并改名 `.bad`；`did-fail-load`、`render-process-gone`、渲染空白自动退回内置界面；导入时先校验再落盘；修正「恢复内置界面」加载路径；主进程异常写日志不再静默退出
