# 数据工作台 · 切分版（开发用）

这个目录是"分文件"的开发版，改功能在这里改；发给别人用的是打包出来的单文件 `../dist/index.html`。

## 文件是干什么的

| 文件 | 内容 | 什么时候改它 |
|---|---|---|
| `index.html` | 只剩页面骨架 + 三行引用 | 基本不动（改 title、加 meta 除外） |
| `style.css` | 全部样式（原来内嵌在 `<style>` 里） | 改配色、间距、布局 |
| `app.js` | 全部业务逻辑（原来 6000 多行里除了 SheetJS 和 CSS 的部分） | 改功能，基本都是改这里 |
| `lib/xlsx.full.min.js` | SheetJS 库（原来内嵌，占了大半个文件） | 不要改，要换版本就整体替换 |
| `build.py` | 把上面四个拼回单文件 | 不改 |

## 怎么跑

在上一级目录（`da-workbench`）起服务：

```
python3 -m http.server 8765
```

然后打开 `http://localhost:8765/app/index.html`。

## 怎么出单文件版

```
python3 app/build.py
```

输出 `../dist/index.html`（约 1.35MB），一个文件就能双击打开、也能发给别人。

## 改代码前先看这几条

1. **顶部导航 / 左侧栏**：文件里有一堆 `renderSidebar` / `renderTabs` 的历史版本，都是被后面覆盖的。真正生效的那一版有 `★ 当前生效` 注释，**只改那一处**，改别的地方不会有效果。
2. **不要再加 `setInterval` 兜底**：原来有两处定时轮询（修标题图标、插清洗方案卡片），已经换成"渲染后钩子"（见 `renderAll` 包装处），加新东西也挂到那个钩子上。
3. **清洗方案引擎**：从 `function stepUnion(` 往后是各步骤实现，加新步骤就在那一串里加，再在 `stepLabel` / `cpStepForm` / `cpStepConfirm` / `runPlan` 四处登记。
4. **数据落在 localStorage**：键是 `data_workbench_v1`，`persist()` 是唯一写入口——以后换本地数据库只改这一处。
