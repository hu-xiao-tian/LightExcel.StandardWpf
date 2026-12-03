# LightExcel.StandardWpf

`LightExcel.StandardWpf` 是 `LightExcel.Core` 和 `LightExcel.DataExchange` 两个 NuGet 包的 WPF 演示项目。

- `LightExcel.Core` 提供 `SpreadsheetVisual` 表格控件，以及多级表头、排序、筛选和分页等功能。[NuGet 包](https://www.nuget.org/packages/LightExcel.Core/)
- `LightExcel.DataExchange` 提供流式 XLSX 和 CSV 导入导出，支持导出当前视图或全部源数据，以及在 XLSX 中保留多级表头和单元格合并。[NuGet 包](https://www.nuget.org/packages/LightExcel.DataExchange/)

## 演示内容

项目内置 5 个可交互实战页面，涵盖 LightExcel 3.1.47 全部核心能力（含自适应零 GC `ColumnarSheetTable` 一行直读库与纯 LINQ 风格增删改查、200 万行筛选弹窗 2 ms 联动、XLSX 样式/格内控件/WPS `=DISPIMG` 与 Excel 嵌图完整回环、默认开启的 `WheelMovesSelection` 滚轮选中跟随、`Shift+滚轮` 横向滚动、`ScrollIntoView`、双击列边自适应列宽、`Delete`/`Backspace` 快捷清空编辑、边缘拖选持续滚屏、Apple macOS 风格列拖动换位、千万行 `PagedSheetDataSource` 原地换列与切页保序、`RowStyle` 条件行背景/前景与标准 WPF 样式宽容、表级内容主对齐及 `Items` 兼容别名）：

- **订单表格 · 三级表头**：使用 MVVM 将 10 万行 SQLite 模拟订单绑定到 `SpreadsheetVisual`，完整提供实时开关栏（只读整行 / 允许选中 / 多选行 / 复制粘贴 / 排序 / 筛选 / 列设置菜单 / 拖列 / 调宽 / 行号 / Ctrl+F 查找 / 查询索引 / 冻结列 / 深浅主题切换）、**`CellsMerging` 自定义拦截钩子**、**代码流式合并求和（Sum / Average / Compute）与二维 Grid 矩形合并**、自动跟随主题的标准表头/行右键菜单、以及 XLSX（含主题样式与嵌图）/ CSV 导入导出与合并视图导出。
- **全字段订单 · 100 列**：复用同一页面代码承载 100 列 × 200 万行宽表大数据集。
- **LRU 分页 · 千万行**：`PagedSheetDataSource` 千万级超大数据按需分页、O(1) 原地列换位与极速双向滚动演示。
- **星号列宽 · 格内控件 · 合并**：纯 MVVM 演示 `Width="*"` / `100*` 比例列宽自适应、Apple 风格日历弹窗、零开销格内控件（文本 / `SheetButtonColumn` 快捷按钮 / 下拉选择 / 日期选择 / 勾选框 / 滑动开关 / 进度条 / `SheetImageColumn` 异步缩略图）、全面开放的 `SheetTemplateColumn` 视口虚拟化自定义 WPF 模板、控件列分组合并联动、实时动态汇总行、XLSX 样式/控件/WPS 嵌图完整回环以及自动换肤标准右键菜单。
- **列式纯内存 · 200万库**：使用自适应零 GC 列式表 `ColumnarSheetTable` 多路并行直读 1.42 GB SQLite（200 万行 × 100 列 = 2 亿格，仅占 **~427 MB**、**0 GC 对象引用**，对比传统 POCO 约 4.6 GB / DataTable 约 12 GB），并演示 2 ms 筛选弹窗联动、零装箱排序/查找与纯 LINQ 风格 `Where(r => ...)` / `Set` / `AddRow` / `Delete` / 聚合统计。

## 72 小时（3 天）极限耐力测试

最新一轮 72 小时极限长测（`v3.1.23` 含 `RowStyle`、表级主对齐、`0→N` 异步首帧锁步与 `Items` 别名）持续 **4,320.09 分钟（满 72.00 小时）**，6 个独立高压 WPF 进程并发，累计 **1,575 万轮、58.70 亿次操作、1,688 万次断言通过、0 崩溃、0 重启、退出后 `EngineReservedBytes = 0`**（注：第 30 小时测试机外部桌面会话切换引发 `Soak01` 下拉弹窗失焦误报 1 次，其余 72 小时零缺陷；另有 24 小时 0 异常基线报告同步保留）。

[![72 小时耐力测试末段的百万行滚动界面](docs/endurance-72h-report/screenshots/soak02_h71.png)](docs/endurance-72h-report/screenshots/soak02_h71.png)

百万行滚动场景在测试最后一小时的实拍。

| 测试场景 | 72h 累计计数 | 41h 纯稳态斜率 & 性能结果 |
| --- | ---: | --- |
| 单元格合并、格内按钮、滑块模板与 `RowStyle` | 763,968 次操作 | 190,992 轮，Priv `+0.027 MB/h`，GDI `0/h` |
| 百万行 + `RowStyle` + 居中高速滚动 | 53,835,000 次滚动 | 收官 **262.0 FPS**，P95 **6.89 ms**，Heap `-0.004 MB/h` |
| 数据增删改、排序、筛选与撤销 | 5,565,980 次操作 | 1,113,196 轮，结束托管堆 **6.57 MB**，Handles `0/h` |
| 高频创建/销毁 + `0→N` 锁步防泄漏 | **785,125 次建删** | 结束托管堆 **0.83 MB**，**GDI/USER/Handles 全 `0/h`** |
| XLSX（含合并）/ CSV 往返导入导出 | **5,764,100,000 个单元格** | 230,564 轮，结束私有内存 94.7 MB（低于基线 10 MB） |
| 4 表同屏并发 + 主题与 DPI 切换 | 45,107,480 次操作 | 11,276,870 轮，收官 **154.5 FPS**，Visual 节点恒定 24 |

完整 72 小时离线报告（下载后浏览器打开可查看完整 3 天曲线与第 72 小时实拍截图）：[72h 详细总结](docs/endurance-72h-report/72h-endurance-report.md) · [72h HTML 监控台](docs/endurance-72h-report/72h-endurance-dashboard.html) · [72h 原始 JSON](docs/endurance-72h-report/72h-endurance-report.json)

历史 24 小时基线报告（0 异常）：[24h HTML 监控台](docs/endurance-24h-report/24h-endurance-dashboard.html) · [24h 原始 JSON](docs/endurance-24h-report/24h-endurance-report.json)

## 快速开始

需要 Windows x64 和 .NET 10 SDK。

1. 在 Visual Studio 打开 `LightExcel.StandardWpf.slnx`，还原 NuGet 包并生成项目。
2. 下载并解压基础示例库。将 `corrugated.db` 放入 `LightExcel.StandardWpf.exe` 同级的 `data` 文件夹。如果文件夹不存在，先新建它。
3. 启动程序，点击「加载数据库订单」。如果要运行 200 万行压测，将 `corrugated-2m.db` 也放到同一个 `data` 文件夹，重新启动程序后打开「全字段订单 · 100 列」或「列式纯内存 · 200万库」。

## 数据库下载

- **基础示例库**包含 10 万行订单，启动程序需要它。[下载 `corrugated.zip`（约 14 MiB）](https://github.com/hu-xiao-tian/LightExcel.StandardWpf/releases/download/test-data-corrugated-2m/corrugated.zip)
- **可选压测库**包含 200 万行订单，用于大容量数据演示。[下载 `corrugated-2m.zip`（约 283 MiB）](https://github.com/hu-xiao-tian/LightExcel.StandardWpf/releases/download/test-data-corrugated-2m/corrugated-2m.zip)

## 文档

- 查看如何把 LightExcel 加入自己的 WPF 项目。[接入说明](使用说明.md)
- 查阅表格功能、属性和用法。[使用手册](使用手册.md)

本项目采用 Apache 2.0 许可证。[查看许可证](LICENSE)
