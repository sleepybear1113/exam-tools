# 免构建 → Vite + SFC 迁移评估

日期：2026-12-04　范围：整个 exam-tools 仓库　结论：**可分阶段推进，但不建议一次性全量迁移**

---

## 0. 先纠正一个前提

仓库里**没有任何 CDN 引用**（16 个页面 0 处 `http(s)://` 资源）。现在的形态是：

```html
<script src="../../lib/vue/3.5.20/vue.global.prod.js"></script>
<script src="./js/app.js"></script>
```

即「UMD 全局脚本 + script 顺序加载」的**免构建（no-build）**方案。它和 CDN 的共同点是：没有模块系统、没有 tree-shaking、依赖全量加载；区别是资源自托管、离线可用。下面的对比都基于这个真实形态。

---

## 1. 现状量化

| 项 | 数值 |
| --- | --- |
| HTML 页面 | 16 个 / 3,865 行 / 191.5 KB |
| JS 文件 | 28 个 / 13,466 行 / 547.8 KB |
| CSS 文件 | 14 个 / 7,476 行 / 146.9 KB |
| 每页 JS 规模 | 中位数 ~700 行，最大 `data-statistics` 3,343 行 |
| 依赖形态 | 0 处 CDN，全部 `lib/` 下 UMD 文件 |

### 库使用面

| 库 | 引用页面数 | 体积（raw / gzip） |
| --- | --- | --- |
| vue.global.prod.js | 11 | 155 KB / 57 KB |
| xlsx.full.min.js | 7 | 930 KB / 328 KB |
| xlsx.mini.min.js | 5 | 273 KB / 84 KB |
| bootstrap css+js | 9 / 8 | 305 KB / 54 KB |
| exceljs.min.js | 2 | 926 KB / 252 KB |
| jszip.min.js | 3 | 95 KB / 28 KB |
| pdfjs | 1 | 1.3 MB / 400 KB |

### 单页首屏传输量（实测，脚本 + 样式 + 内联）

| 页面 | raw | gzip |
| --- | --- | --- |
| gaokao/art | 2,192 KB | 695 KB |
| gaokao/kw-data-detail | 2,103 KB | 657 KB |
| common/exam-rooms-arrange | 1,459 KB | 454 KB |
| gaokao/data-statistics | 1,245 KB | 421 KB |
| 其余 12 页 | 16 KB ~ 1,128 KB | 5 ~ 395 KB |

`kw-data-detail` 只有 1,631 行业务代码，却要下载 2.1 MB，因为 `xlsx.full` + `exceljs` 各自 ~930 KB 全量加载，且 exceljs 只在点"导出"时才需要。

### 代码形态

| 指标 | 结果 |
| --- | --- |
| 含 `import`/`export` 的 JS | 2 / 28 |
| 使用 `var` 的文件 | 13 / 28 |
| IIFE 包裹 | 17 / 28 |
| `window.xxx =` 挂载 | 2 处 |
| `console.log` 残留 | 0 |

### 重复实现的逻辑（打包后可共享）

| 逻辑 | 重复出现 |
| --- | --- |
| `sheet_to_json` 读表 | 11 个 JS 文件 |
| `XLSX.read` | 7 |
| `FileReader` | 6 |
| `writeBuffer` / 导出 | 6 |
| `URL.createObjectURL` 下载 | 5 |
| 拖放 `dragover`/`drop` | 5 |
| `localStorage` 读写 | 7 |

### 样式重复

14 个 CSS 两两相似度 0.82 ~ 0.99（同一套设计语言被反复手写），其中 `kw-data-detail/css/style.css` 就是在 `data-statistics/css/style.css` 后追加而成（相似度 0.90，前者 31 KB / 后者 21 KB）。**不是字节复制，但维护时改一处要同步改多处。**

---

## 2. 构建实测（临时工程，未改动仓库）

环境：Vite 8.4.1 + @vitejs/plugin-vue 6.1.1 + vue 3.5.47 + xlsx 0.18.5 + exceljs 4.4.0，最小页面引用三个库并完成"读 xls → 渲染表格 → 导出带边框 xlsx"。

| 方案 | 首屏 JS (raw / gzip) | 导出用 chunk（懒加载） | 构建耗时 |
| --- | --- | --- | --- |
| 现在（免构建） | 2,010 KB / 636 KB | — | 0 |
| 单包全量打包 | 1,321 KB / 393 KB | — | 504 ms |
| `import('exceljs')` 动态导入 | 396 KB / 139 KB | 927 KB / 256 KB | 452 ms |
| 上一条 + `xlsx.mini` | 300 KB / 103 KB | 927 KB / 256 KB | 456 ms |

- dev server：`ready in 446 ms`
- 二次构建（有缓存）：0.45 ~ 0.5 s

**关键数字**：只做"打包 + exceljs 懒加载"，首屏 gzip 从 636 KB 降到 139 KB（**-78%**）；再把 `xlsx.full` 换成 `mini` 可到 103 KB（-84%）。

---

## 3. 四维对比

### 3.1 运行

| 维度 | 免构建（现状） | Vite 构建 |
| --- | --- | --- |
| 首屏 JS | 2.0 MB raw / 636 KB gz（kw 页） | 396 KB / 139 KB（同功能） |
| HTTP 请求 | 6 ~ 10 个 | 1 ~ 3 个 |
| 缓存粒度 | 整库文件，换版本需全量重下 | 内容哈希，按 chunk 精确失效 |
| 未用代码 | 全量加载（exceljs 的读文件能力、xlsx 的多格式） | tree-shaking + 代码分割 |
| `file://` 直接双击 | ✅ 可用（拖拽读取走 FileReader，无需 fetch） | ❌ ES module 在 `file://` 下被 CORS 拦截 |
| 离线 / 内网 | ✅ 拷目录即用 | 需先构建，再拷 `dist/` |
| 首字节含义 | HTML 直出 | 需 http 服务或静态托管 |

> 运行侧的取舍很清楚：**构建版更快，但不再"双击即用"**。这个项目现在的使用方式（本地 `python -m http.server` 或 GitHub Pages）两者都可行；如果经常把某个工具目录单独发给同事，免构建更省事。

### 3.2 构建

| 维度 | 免构建 | Vite |
| --- | --- | --- |
| 构建步骤 | 无 | `npm run build` 0.5 s；dev 启动 0.45 s |
| 修改反馈 | 保存 → 手动刷新（1~3 s，状态丢失） | HMR 模块级热替换（Vite 特性，通常 < 100 ms，不丢状态） |
| 依赖升级 | 手工下载放进 `lib/`，再改引用它的 7~11 个 HTML | `npm i vue@x` 一次到位 |
| 依赖一致性 | 靠人工，容易出现 `xlsx.full` / `xlsx.mini` 版本漂移 | `package-lock.json` 锁定 |
| 环境门槛 | 有浏览器就行 | 需要 Node ≥ 18、`node_modules`、构建产物管理 |
| 部署 | 提交即生效（GitHub Pages 直接读仓库） | 需 Actions 构建或提交 `dist/` |

### 3.3 可读性

| 维度 | 免构建 | Vite + SFC |
| --- | --- | --- |
| 单页结构 | `index.html`(246 行模板) + `processor.js` + `app.js`，靠 script 顺序串联 | `App.vue` 内 `<template>` / `<script setup>` / `<style scoped>` 同文件 |
| 模板与逻辑 | 分离在两个文件，改一个字段要来回跳 | 同屏，IDE 可跳转、补全、重命名 |
| 组件复用 | 靠复制 HTML 片段 | `<ResultTable :rows="..." />` |
| 样式作用域 | 全局，靠 BEM/前缀避让 | `scoped` 自动隔离 |
| 类型提示 | 无（JSDoc 可选） | `lang="ts"` 可选，`.d.ts` 提供库类型 |
| 命名空间 | 全局 `window.KwDetail`，重名风险 | ES module 显式 import |

现状其实不算差：`kw-data-detail` 已经把纯逻辑抽成 `processor.js`（可在 Node 里直接跑回归），这是免构建形态里做得较好的部分。可读性差距主要体现在**页面数量增长后**——16 个页面各有一套 `app.js`，跳转靠全局变量名约定。

### 3.4 可维护性

| 维度 | 免构建 | Vite |
| --- | --- | --- |
| 新增一个工具页 | 复制一套 HTML + CSS + JS（现状 CSS 相似度 0.82~0.99 即证据），改 3~9 个 script 标签 | 新建一个 SFC + 路由/入口，共享 `composables/` 与主题包 |
| 修公共 bug | 同一段读表逻辑在 11 处，逐个改 | 改一处 `useSheet()` |
| 统一视觉 | 14 份 CSS 手工同步 | 一套 `tokens.css` + 组件样式 |
| 测试 | 纯逻辑文件可在 Node 跑（现在已能做到） | 同样可跑，且 `vitest` 直接认 ESM |
| 全局污染 | 17/28 是 IIFE，靠自执行隔离 | 天然模块作用域 |
| 上手成本 | 新人只需浏览器 + 编辑器 | 需懂 npm / 构建 / 部署链路 |
| 长期风险 | 依赖版本漂移、样式分叉、页面间行为不一致 | 构建配置与依赖升级维护 |

---

## 4. 迁移成本与风险

### 规模与工时估算

| 分层 | 页面 | JS 行数 | 估算 |
| --- | --- | --- | --- |
| 复杂 | data-statistics 3343 / kw-data-detail 1631 / art 1467 | 6,441 | 1.5~2 天/页 |
| 中等 | exam-rooms-arrange 1245 / process-exam-data 1201 / exam-box-print 1013 / exam-materials-print 984 / kc-arrange-check 700 / gk-baoming 672 / xk-baoming 668 / art/table-sticker 648 | 7,131 | 0.5~1 天/页 |
| 简单 | tijian 472 / zikao-materials 296 / watermark 249 / zikao-sticker 156 / 首页 7 | 1,180 | 2~4 小时/页 |
| 共享层 | 读表 / 导出 / 下载 / 拖放 / 主题 | — | 2~3 天 |

单人合计约 **3~4 周**（不含回归测试）。若只迁前 3 个复杂页 + 共享层，约 **1 周**，可覆盖 60% 的代码量。

### 已识别的坑

1. **`xlsx` 版本陷阱**：npm 上最新仍是 `0.18.5`，项目用的是 `0.20.3`（SheetJS 自 0.19 起不再发布 npm）。迁移时必须二选一：
   - `npm i https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz`
   - 或降级到 0.18.5 并回归 xls 兼容性
2. **pdfjs worker**：`pdf.worker.min.js` 需用 `new URL('./pdf.worker.min.js', import.meta.url)` 方式引入，否则构建后 404。
3. **URL 结构**：必须用 Vite 多入口（`build.rollupOptions.input`）保留 `/gaokao/xxx/index.html` 路径，否则首页的 16 个链接全部失效。
4. **GitHub Pages**：现在"提交即上线"，迁移后需要 Actions 构建（或把 `dist/` 一起提交），部署链路变长。
5. **ExcelJS 全量**：`exceljs` 的 browser bundle 本身 ~927 KB，tree-shaking 效果有限，只能靠懒加载规避首屏开销。

---

## 5. 建议路径

| 阶段 | 内容 | 风险 | 产出 |
| --- | --- | --- | --- |
| P0 | 不动构建，先抽共享：`lib/` 版本集中登记 + 统一 CSS 变量/组件类 + 把 11 处读表逻辑收敛成一个 `excel-io.js` | 低 | 立刻减少重复，不改变运行方式 |
| P1 | 单页试点：`kw-data-detail` 迁到 Vite + SFC（它已有纯逻辑分层，1631 行，最合适） | 中 | 验证构建、HMR、体积收益 |
| P2 | 多入口工程：把 P1 的经验套到 `data-statistics` 与 `art`，保留原 URL | 中 | 覆盖 60% 代码量 |
| P3 | 其余页面按"最近是否改过"排序迁移，长期不动的页面留在免构建 | 低 | 渐进收敛 |

### 什么情况下不值得迁

- 页面不再增加、只需偶尔改一两行：构建链路带来的 Node/部署成本 > 收益
- 需要把单个工具目录直接发给别人双击使用：构建产物做不到 `file://` 直开
- 目标只是"首屏更快"：把 `xlsx.full` 换成 `mini`、exceljs 改成点击导出时才 `import`，在现有免构建形态下也能拿到大部分收益（只是没有打包器时，动态 import 需要手写 `<script>` 注入或用原生 `import()`）

---

## 6. 一句话结论

**这个项目的痛点不在"没有构建"，而在"公共逻辑与样式被复制了 11 次、每个页面都全量加载 2 MB 的库"。**

构建能同时解决这两件事（共享模块 + tree-shaking/懒加载），实测首屏降 78%；代价是引入 Node 环境、部署链路，并失去 `file://` 双击可用。以 16 页 / 1.5 万行的规模，建议按 P0→P1→P2 渐进推进，先用 `kw-data-detail` 一页验证收益，再决定是否铺开。
