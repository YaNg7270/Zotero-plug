# Citation Map 引用地图与文库对比

Citation Map 是一个只读的 Windows 本地工具，用于可视化当前 Word 文档中已经通过 Zotero 插入的文献及其引用位置，并与用户选择的 Zotero 标准集合进行双向对比。

## 功能

- 连接当前打开的桌面版 Word 文档。
- 识别正文中的 Zotero 引文字段和合并引用。
- 识别非 Zotero 的纯文本数字引用，并与文末编号参考文献表自动对应。
- 支持方括号、圆括号、中文括号、上标数字以及严格语境下的裸数字引用。
- 显示标题、作者、年份、引用编号和出现次数。
- 显示章节、段落序号、附近文本和格式化引用。
- 支持标题搜索、章节筛选和异常筛选。
- 支持导出 Markdown、Excel、HTML 和 Word 报告。
- 导出文献表包含“来源”，按类型优先使用 DOI、网址、ISBN、arXiv 或 Zotero Key。
- 支持点击引用位置后回到 Word。
- 从 Zotero 集合下拉框选择标准参考文库，固定递归包含全部子集合。
- 显示已匹配、Word 已引用但标准文库缺失、标准文库已有但 Word 未引用、待确认候选和 Zotero 重复条目。
- 按 Zotero key、DOI、ISBN、PMID、arXiv、URL、题名/年份/首位作者的固定顺序匹配。
- 文库对比报告同样支持 Markdown、Excel、HTML 和 Word；Excel 使用五个分类工作表。
- 文末存在但正文未引用的条目单独显示为“仅在参考文献表中”，不计入 Word 已引用统计。

工具不会修改 Word、Zotero 字段或 Zotero 文库，不会重排参考文献编号，也不会评价文献重要性或引用质量。

## 扫描方式

默认使用 Word 的只读 `Content.WordOpenXML` 快速通道，一次取得正文 XML 后在本地解析，避免逐段调用 COM。

- 自动刷新每 15 秒检查一次。
- 上一次扫描完成前不会启动重复扫描。
- 文档未变化时复用缓存结果。
- XML 快速通道失败时自动回退到逐段 COM 兼容扫描。
- Word 定位在用户点击时才通过 COM 查找对应字段。
- 纯文本引用只定位并选择所在段落，不修改数字或参考文献表。

非 Zotero 数字识别完全在本机完成。工具会先读取“参考文献 / References / Bibliography / 书目”区域，再根据编号和上下文识别正文引用；年份、章节号、图表号、百分比和带单位的实验数值不会仅凭数字被当作文献引用。无法匹配的方括号数字只作为待确认异常展示。

第一版仍只扫描正文，不处理脚注、尾注和文本框。

## 文库对比

1. 保持 Zotero 桌面版运行，并启用本地 API。
2. 在 Word 中打开目标文档，点击“扫描文档”。
3. 切换到“文库对比”，选择作为标准参考文库的 Zotero 集合。
4. 页面会自动读取该集合及全部子集合，并生成五类客观结果。
5. Word 重新扫描或集合切换后会自动重算；Zotero 文库发生变化后点击“刷新文库”强制重新读取。

Zotero 接口只使用 `GET /api/users/0/*`。附件、笔记和批注不计入可引用文献数量。第一版不支持群组库。

## 直接使用 EXE（推荐）

1. 保持 Zotero 桌面版运行，并在 Word 中打开目标文档。
2. 双击 [`release/CitationMap.exe`](release/CitationMap.exe)。
3. 在应用窗口中点击“扫描文档”。

EXE 无需安装，也不要求目标电脑安装 Node、npm 或 PowerShell。程序不会打开本地端口，不写注册表；WebView2 缓存和原生加载器存放在 `%LOCALAPPDATA%\CitationMap`。关闭窗口后程序立即退出。

目标电脑需要：

- Windows 10/11 x64。
- 桌面版 Microsoft Word。
- Microsoft Edge WebView2 Runtime；新版 Windows、Edge 或 Office 环境通常已经包含。缺失时程序会显示明确提示。

当前 EXE 未做代码签名，在其他电脑第一次运行时可能出现 Windows SmartScreen 提示。

## 构建单文件 EXE

在开发电脑上运行：

```powershell
npm.cmd install
npm.cmd run package:exe
```

打包命令会依次运行测试、类型检查、无 source map 的生产构建和 x64 原生编译，最终只输出 `release/CitationMap.exe`。WebView2 Runtime 不会被打进 EXE，这是保持小体积和快速启动的关键。

## 开发模式

```powershell
npm.cmd install
npm.cmd run serve:com
```

然后打开：

```text
http://localhost:3210
```

先启动 Zotero，再在 Word 中打开目标文档并点击“扫描文档”。长文档可以开启自动刷新，但每轮扫描会等待上一轮完成。开发模式继续使用 Node 本地服务，便于调试；日常使用请直接打开 EXE。

## 验证

```powershell
npm.cmd test
npm.cmd run build
npm.cmd run package:exe
```

旧的 Office.js 清单和旁加载脚本仍作为 legacy 文件保留，默认工作流使用 COM 本地服务。
