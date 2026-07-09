# 引用地图 — 便携版

双击即用的 Windows 桌面工具，扫描 Word 文档中的 Zotero 引用并生成引用地图，支持与 Zotero 标准文库双向对比。

**基于 Electron 打包，无需安装 Node.js、Office 加载项或任何运行时环境。**

## 下载

进入 [Releases](https://github.com/YaNg7270/Zotero-plug/releases) 下载最新版 `引用地图-x.x.x-x64.exe`。

## 使用

1. 打开 **Word** 和目标文档。
2. 打开 **Zotero**（文库对比需要，开启本地 API）。
3. 双击 `引用地图.exe`。
4. 点击 **扫描文档** 生成引用地图。

所有处理在本地完成，不会修改 Word 文档或 Zotero 文库。

## 截图

| 引用地图视图 | 文库对比视图 |
|---|---|
| ![引用地图](screenshot/citation-map-light.png) | ![文库对比](screenshot/library-comparison-light.png) |

## 功能

- 扫描当前 Word 文档中的 Zotero 插入文献。
- 显示文献标题、作者、年份、引用编号和出现次数。
- 显示所在章节、段落序号、附近文本。
- 支持标题搜索、章节筛选、异常筛选。
- 自动刷新（可选）。
- 导出 Markdown、Excel、HTML、Word 报告。
- 点击引用位置回到 Word 对应段落。
- 选择 Zotero 标准集合进行双向对比（已匹配/待入库/库中未引用/待确认/重复条目）。
- 对比报告同样支持四种格式导出。

## 系统要求

- Windows 10 或 11（64 位）
- [Word](https://www.microsoft.com/microsoft-365/word)（桌面版，用于扫描文档）
- [Zotero](https://www.zotero.org/) 桌面版（用于文库对比，默认开启本地 API）
- PowerShell 5.1+（Windows 10/11 内置）

> 即使没有 Word 或 Zotero，也可以点击"加载示例"体验完整 UI 和导出功能。

## 自行构建

```powershell
npm install
npm run build        # 编译前端 + 服务端模块
npm run dist         # 打包为便携 exe → release/
npm run test         # 运行测试
```

### 预览模式

```powershell
npm run electron:dev # 构建后直接启动 Electron（重新加载更方便）
```

## 架构

```
引用地图.exe
 ├─ Electron (Chromium + Node.js)
 ├─ HTTP 本地服务 (Node.js, 动态端口)
 │    ├─ Word COM ≒ PowerShell ≒ Word.Application
 │    └─ Zotero API ≒ http://127.0.0.1:23119
 └─ React 18 SPA
```

主要技术：Electron 43 · React 18 · Vite 6 · TypeScript 5 · fast-xml-parser

## 许可

MIT
