# Citation Map 引用地图

Citation Map 是一个只读的 Windows 本地工具，用于可视化当前 Word 文档中已经通过 Zotero 插入的文献及其引用位置。

## 功能

- 连接当前打开的桌面版 Word 文档。
- 识别正文中的 Zotero 引文字段和合并引用。
- 显示标题、作者、年份、引用编号和出现次数。
- 显示章节、段落序号、附近文本和格式化引用。
- 支持标题搜索、章节筛选和异常筛选。
- 支持导出 Markdown、Excel、HTML 和 Word 报告。
- 支持点击引用位置后回到 Word。

工具不会修改 Zotero 字段、重排参考文献编号或评价文献重要性。

## 扫描方式

默认使用 Word 的只读 `Content.WordOpenXML` 快速通道，一次取得正文 XML 后在本地解析，避免逐段调用 COM。

- 自动刷新每 15 秒检查一次。
- 上一次扫描完成前不会启动重复扫描。
- 文档未变化时复用缓存结果。
- XML 快速通道失败时自动回退到逐段 COM 兼容扫描。
- Word 定位在用户点击时才通过 COM 查找对应字段。

第一版仍只扫描正文，不处理脚注、尾注和文本框。

## 使用

```powershell
npm.cmd install
npm.cmd run serve:com
```

然后打开：

```text
http://localhost:3210
```

先在 Word 中打开目标文档，再点击“扫描文档”。长文档可以开启自动刷新，但每轮扫描会等待上一轮完成。

## 验证

```powershell
npm.cmd test
npm.cmd run build
```

旧的 Office.js 清单和旁加载脚本仍作为 legacy 文件保留，默认工作流使用 COM 本地服务。
