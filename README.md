# LightExcel · 面向千万行大数据业务的 WPF 表格控件（完整接入指南）

LightExcel 是基于 WPF `DrawingVisual` 自主绘制引擎打造的桌面大数据表格控件，适合订单工作台、生产排程、库存明细、财务报表等需要同时兼顾**超大数据量、多级复杂表头、实时编辑、灵活多行多列合并计算与流畅交互**的 WPF 业务应用。

- **上手门槛低**：一个 `<sheet:SpreadsheetVisual>` 自带滚动条、多级表头、表头筛选菜单、排序、Ctrl+F 查找、底部汇总行、编辑与撤销，**无需手写滚动条、绘制回调或资源释放 boilerplate**。
- **性能强悍**：常规对象集合 / `ObservableCollection<T>` / `DataTable.DefaultView` 支持 **500 万行以内**全功能实时增删改与撤销；内置自适应零 GC 列式表 `ColumnarSheetTable` 支持一行直读任意 `IDataReader` 与纯 LINQ 风格增删改查，**200 万行 × 100 列（2 亿格）仅占 ~427 MB、0 GC 对象引用**，**1000 万行 × 20 列**内存压在 **1 GiB 以内**，滚动 **400+ FPS**。
- **开箱兼容**：同时提供 **`net8.0-windows`** 与 **`net48`**（.NET Framework 4.8）双目标 `AnyCPU` 程序集（当前最新 **`v3.2.1`**），NuGet 按宿主自动选包，直接兼容 `AnyCPU` / `x64` / `ARM64` 项目（百万行以上建议 64 位进程）。
- **v3.2.1 现代架构特性**：**统一 `Columns`（单/多级表头）+ 全量精准命名规范化 + 满血智能提示与纯 MVVM 绑定体系**（汇总支持 MVVM `SummaryCalculator="{Binding ...}"` 与 Code-Behind `SummaryRequested`；合并规则支持 MVVM `CellMergeRules="{Binding ...}"` + `SheetCellMergeRules.Create<T>(...)` 与全量 `o => o.字段` 强类型属性表达式重载；主键列支持 `SheetColumn.IsRowKey` 免手写 `MergeKeyPath`；全量属性、方法与事件 XML 中文注释完整保留到 NuGet 包内；`ItemsSource` 统一兼容集合/列式表/分页 `ISheetDataSource`；`SelectionMode` 统一多选；`Items` 单一视图集合；`TableSettings` + `SaveTableSettings`/`SettingsKey`；`IsFilterIndexEnabled`；`IsAutoMergeEnabled` + `CanUserMergeCells`）；全链路列式零装箱与自动物化、25× Win32 极速复制、`{sheet:SelectedRow}`/`{sheet:SelectedRows}`、全局主题切换、首帧零延迟记忆恢复与最小化零白屏回显。

> **🚀 官方完整开源演示项目（强烈推荐先跑一遍，1 分钟直观体验全部核心能力与源码写法）**
>
> GitHub 地址：[https://github.com/hu-xiao-tian/LightExcel.StandardWpf](https://github.com/hu-xiao-tian/LightExcel.StandardWpf)
>
> ```powershell
> git clone https://github.com/hu-xiao-tian/LightExcel.StandardWpf.git
> cd LightExcel.StandardWpf
> dotnet build -c Release
> ```
>
> 运行演示需要 Windows x64 和 .NET 10 SDK。构建后，在 `bin/Release/net10.0-windows/` 下新建 `data` 目录。
> - 下载并解压基础示例库，将 `corrugated.db` 放入 `data`。[下载基础示例库](https://github.com/hu-xiao-tian/LightExcel.StandardWpf/releases/download/test-data-corrugated-2m/corrugated.zip)
> - 如需运行 200 万行演示，将压测库解压得到的 `corrugated-2m.db` 也放入 `data`。[下载 200 万行压测库](https://github.com/hu-xiao-tian/LightExcel.StandardWpf/releases/download/test-data-corrugated-2m/corrugated-2m.zip)
> - 启动 `bin/Release/net10.0-windows/LightExcel.StandardWpf.exe`。
>
> 演示项目内置 5 个实战演示页，所有核心能力均有实时开关与完整 MVVM 源码可直接照搬：
> - **订单表格 · 三级表头**：20 列三级表头 + 10 万行实战、全功能开关（只读整行 / 禁止选中 / 多选 / 复制粘贴 / 排序 / 筛选 / 列设置 / 拖列 / 调宽 / 行号 / Ctrl+F / 冻结列 / 深浅色主题）、代码流式合并求和与二维 Grid 矩形合并、自动跟随主题的标准右键菜单、XLSX（含样式与嵌图）/ CSV 导入导出。
> - **全字段订单 · 100 列**：复用同一页面代码承载 100 列 × 200 万行宽表大数据集。
> - **LRU 分页 · 千万行**：`PagedSheetDataSource` 千万级超大数据按需分页与双向极速滚动演示。
> - **星号列宽 · 格内控件**：`Width="*"` 自适应无多余横向滚动条、`IsSelectionEnabled="False"` 禁止选中、全部零开销格内控件（文本 / 按钮 / 下拉选择 / 日期选择 / 勾选框 / 滑动开关 / 进度条 / 异步图片 / 自定义模板）与实时动态汇总行、XLSX 样式/控件/嵌图完整回环。
> - **列式纯内存 · 200万库**：`ColumnarSheetTable` 一行直读 1.42 GB SQLite（200 万行 × 100 列 = 2 亿格仅占 **~427 MB**、0 GC 对象引用），演示自适应零 GC 压缩、2 ms 表头筛选联动搜索与纯 LINQ 风格增删改查。

---

## 目录

1. [安装](#1-安装)
2. [3 分钟跑通第一个完整示例（直接复制运行）](#2-3-分钟跑通第一个完整示例直接复制运行)
3. [常用属性与默认值速查表](#3-常用属性与默认值速查表)
4. [多级表头、列格式与冻结列](#4-多级表头列格式与冻结列)
5. [排序、表头筛选、代码筛选、查找与底部实时汇总行](#5-排序表头筛选代码筛选查找与底部实时汇总行)
6. [整行条件着色（RowStyle）与单列条件着色（ColumnStyles）](#6-整行条件着色rowstyle与单列条件着色columnstyles)
7. [编辑、整行多选、复制粘贴与撤销重做](#7-编辑整行多选复制粘贴与撤销重做)
8. [数据区合并全指南（自动合并 / 多行多列代码合并 / 二维 Grid / 加减乘除计算）](#8-数据区合并全指南自动合并--多行多列代码合并--二维-grid--加减乘除计算)
9. [内置「表格设置...」、列管理与布局记忆](#9-内置表格设置列管理与布局记忆)
10. [Excel (.xlsx) 与 CSV 高速导入导出](#10-excel-xlsx-与-csv-高速导入导出)
11. [列式纯内存表：自适应零 GC 压缩与 LINQ 风格增删改查（ColumnarSheetTable）](#11-列式纯内存表自适应零-gc-压缩与-linq-风格增删改查columnarsheettable)
12. [千万～亿级超大数据 LRU 按需分页（PagedSheetDataSource）与三档选型](#12-千万亿级超大数据-lru-按需分页pagedsheetdatasource与三档选型)
13. [实测性能与常见问题 FAQ](#13-实测性能与常见问题-faq)
14. [问题反馈与授权](#14-问题反馈与授权)

---

## 1. 安装

支持 Windows WPF。当前版本 **`3.2.1`**，`LightExcel.Core` 和 `LightExcel.DataExchange` 同时包含 `net8.0-windows` 与 `net48` 资产，分别供 .NET 8 及以上和 .NET Framework 4.8 项目使用。NuGet 会为宿主自动选择对应程序集。

.NET Framework 4.8 宿主可启用自动程序集绑定重定向，发布时应带上 NuGet 还原的运行依赖。本文的高负载性能数据来自现代 .NET 测试环境，4.8 的容量与耗时以实际宿主测试为准。

- 仅使用表格控件时安装 `LightExcel.Core`：
  ```powershell
  dotnet add package LightExcel.Core
  ```
- 需要 Excel（`.xlsx`）或 CSV 导入导出时安装 `LightExcel.DataExchange`（自动依赖 `LightExcel.Core`）：
  ```powershell
  dotnet add package LightExcel.DataExchange
  ```

> 离线 / 完整中文技术手册已随包打包在 `.nupkg` 内的 `docs/使用手册.md` 中。

### 命名空间与从 v2.x 升级到 v3.0.0

自 `v3.0.0` 起，程序集正式统一为 **`LightExcel.Core.dll`**（不再使用历史名 `LightExcel.Benchmark.dll`），并新增 WPF 统一 XAML 命名空间 URI：

- **XAML 一行引入**（同时包含 `SpreadsheetVisual`、`SheetColumn`、`SheetColumnGroup` 等）：
  ```xml
  xmlns:sheet="http://schemas.lightexcel.dev/wpf"
  <!-- 也支持简写：xmlns:sheet="http://lightexcel.dev/wpf" -->
  ```
- **C# 命名空间**：`LightExcel.Controls`、`LightExcel.Models`、`LightExcel.Queries`、`LightExcel.Memory`、`LightExcel.Engine`、`LightExcel.DataExchange`。
- **从 `v2.0.x` 升级只需 3 步全局替换**：
  1. XAML 中的 `clr-namespace:LightExcel.Controls;assembly=LightExcel.Benchmark` / `clr-namespace:LightExcel.Benchmark.Models;assembly=LightExcel.Benchmark` → 直接改为 `http://schemas.lightexcel.dev/wpf`（或 `assembly=LightExcel.Core`）。
  2. C# 中的 `LightExcel.Benchmark.Models` / `.Queries` / `.Memory` / `.Layout` → 改为 `LightExcel.Models` / `.Queries` / `.Memory` / `.Layout`。
  3. 仅直接访问底层引擎类型时：`LightExcel.Benchmark.Controls` → `LightExcel.Engine`（`SheetCellRange` / `SheetSortingEventArgs` / `SheetSelectedItems` 已收拢至 `LightExcel.Controls`）。

---

## 2. 3 分钟跑通第一个完整示例（直接复制运行）

新建任意 **`.NET 8 / 9 / 10+` 或 `.NET Framework 4.8` WPF** 项目并安装 `LightExcel.DataExchange` 后，把下面两段代码分别贴入 `MainWindow.xaml` 和 `MainWindow.xaml.cs` 即可直接运行（自带三级表头、冻结列、排序、筛选、编辑、撤销、整行/单列变色与实时汇总行）：

### `MainWindow.xaml`

```xml
<Window x:Class="MyApp.MainWindow"
        xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        xmlns:sheet="http://schemas.lightexcel.dev/wpf"
        Title="LightExcel 快速示例" Width="1100" Height="640">
    <Grid Margin="12">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto" />
            <RowDefinition Height="*" />
        </Grid.RowDefinitions>

        <StackPanel Orientation="Horizontal" Margin="0,0,0,8">
            <Button Content="导出当前视图 XLSX" Click="ExportView_Click" Padding="12,5" Margin="0,0,8,0" />
            <Button Content="代码合并并求和" Click="ApplyComputedMerge_Click" Padding="12,5" Margin="0,0,8,0" />
            <Button Content="清除代码合并" Click="ClearMerge_Click" Padding="12,5" />
        </StackPanel>

        <sheet:SpreadsheetVisual Grid.Row="1"
                                 x:Name="Sheet"
                                 ItemsSource="{Binding Orders}"
                                 Columns="{Binding OrderColumns}"
                                 SelectedItems="{Binding SelectedOrders, Mode=OneWayToSource}"
                                 SelectedIndex="0"
                                 FrozenColumnCount="2"
                                 IsReadOnly="False"
                                 CanUserSortColumns="True"
                                 CanUserFilterColumns="True"
                                 CanUserCopyPaste="True"
                                 CanUserHideColumns="True"
                                 SaveTableSettings="True"
                                 SummaryRequested="Sheet_SummaryRequested">
            <!-- 整行按优先级着色 -->
            <sheet:SpreadsheetVisual.RowStyle>
                <Style TargetType="DataGridRow">
                    <Style.Triggers>
                        <DataTrigger Binding="{Binding Priority}" Value="加急">
                            <Setter Property="Foreground" Value="#FF6B6B" />
                        </DataTrigger>
                        <DataTrigger Binding="{Binding Priority}" Value="普通">
                            <Setter Property="Foreground" Value="#FFD166" />
                        </DataTrigger>
                    </Style.Triggers>
                </Style>
            </sheet:SpreadsheetVisual.RowStyle>

            <!-- 单列按状态单独着色（覆盖 RowStyle，未命中自动回退） -->
            <sheet:SpreadsheetVisual.ColumnStyles>
                <Style x:Key="Status" TargetType="TextBlock">
                    <Setter Property="TextAlignment" Value="Center" />
                    <Style.Triggers>
                        <DataTrigger Binding="{Binding Status}" Value="已完成">
                            <Setter Property="Foreground" Value="#22C55E" />
                        </DataTrigger>
                        <DataTrigger Binding="{Binding Status}" Value="生产中">
                            <Setter Property="Foreground" Value="#FB923C" />
                        </DataTrigger>
                    </Style.Triggers>
                </Style>
            </sheet:SpreadsheetVisual.ColumnStyles>
        </sheet:SpreadsheetVisual>
    </Grid>
</Window>
```

### `MainWindow.xaml.cs`

```csharp
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Windows;
using LightExcel.Models;
using LightExcel.DataExchange;

namespace MyApp;

public partial class MainWindow : Window
{
    public ObservableCollection<OrderItem> Orders { get; } = [];
    public ObservableCollection<OrderItem> SelectedOrders { get; set; } = [];
    public SheetColumnCollection OrderColumns { get; }

    public MainWindow()
    {
        InitializeComponent();

        // 1. 统一 Columns 构造多级表头（叶列显式属性一目了然，分组用 AddGroup 清晰嵌套）
        OrderColumns = new SheetColumnCollection()
            .Add(new SheetColumn { BindingPath = "OrderNo", Header = "订单号", Width = 140, IsReadOnly = true })
            .Add(new SheetColumn { BindingPath = "OrderDate", Header = "订单日期", Width = 110, StringFormat = "{0:yyyy-MM-dd}" })
            .AddGroup("客户与订单信息", g => g
                .AddGroup("客户资料", sub => sub
                    .Add(new SheetColumn { BindingPath = "Industry", Header = "客户行业", Width = 100, MergePolicy = SheetMergePolicy.SameValue })
                    .Add(new SheetColumn { BindingPath = "Customer", Header = "客户名称", Width = 130 }))
                .AddGroup("执行与金额", sub => sub
                    .Add(new SheetColumn { BindingPath = "Status", Header = "订单状态", Width = 96 })
                    .Add(new SheetColumn { BindingPath = "Priority", Header = "优先级", Width = 80 })
                    .Add(new SheetColumn { BindingPath = "Quantity", Header = "数量", Width = 90, StringFormat = "N0" })
                    .Add(new SheetColumn { BindingPath = "Amount", Header = "金额", Width = 110, StringFormat = "N2" })));

        // 2. 填充示例数据
        Orders.Add(new() { OrderNo = "SO-001", OrderDate = new(2026, 5, 1), Industry = "电子制造", Customer = "富士康", Status = "已完成", Priority = "普通", Quantity = 100, Amount = 12500m });
        Orders.Add(new() { OrderNo = "SO-002", OrderDate = new(2026, 5, 1), Industry = "电子制造", Customer = "立讯精密", Status = "生产中", Priority = "加急", Quantity = 200, Amount = 26000m });
        Orders.Add(new() { OrderNo = "SO-003", OrderDate = new(2026, 5, 2), Industry = "食品饮料", Customer = "三只松鼠", Status = "已完成", Priority = "低", Quantity = 50, Amount = 4200m });
        Orders.Add(new() { OrderNo = "SO-004", OrderDate = new(2026, 5, 2), Industry = "食品饮料", Customer = "稻香村", Status = "已完成", Priority = "普通", Quantity = 80, Amount = 6800m });

        DataContext = this;
    }

    // 3. 后台实时汇总事件（XAML 输入 SummaryRequested= 按 Tab 自动生成，支持同步赋值或后台线程计算）
    private void Sheet_SummaryRequested(object? sender, SheetSummaryRequestedEventArgs e)
    {
        e.CalculateInBackground((view, token) => view.RowCount == 0 ? null : new
        {
            OrderNo = $"共 {view.RowCount:N0} 单",
            Quantity = view.SumDecimal("Quantity", token).ToString("N0"),
            Amount = $"合计 {view.SumDecimal("Amount", token):N2}"
        });
    }

    // 4. 代码流式合并：同行业合并数量并自动相加、合并金额并显示自定义汇总
    private void ApplyComputedMerge_Click(object sender, RoutedEventArgs e)
    {
        Sheet.ConfigureCellMerges<OrderItem>(m => m
            .WhenSame(o => o.Industry, g => g
                .Merge("Industry")
                .Merge("Quantity").Sum(o => o.Quantity, format: "N0")
                .Merge("Amount").Compute(rows => $"小计 {rows.Sum(r => r.Amount):N2}")));
    }

    private void ClearMerge_Click(object sender, RoutedEventArgs e) => Sheet.ClearConfiguredCellMerges();

    private async void ExportView_Click(object sender, RoutedEventArgs e)
    {
        await Sheet.ExportAsync("Orders-View.xlsx", new FileExportOptions
        {
            Overwrite = true,
            CellMergeMode = Sheet.CanUserMergeCells || Sheet.IsAutoMergeEnabled
                ? CellMergeExportMode.CurrentView
                : CellMergeExportMode.Flat
        });
        MessageBox.Show("导出成功：Orders-View.xlsx");
    }
}

public sealed class OrderItem : INotifyPropertyChanged
{
    public string OrderNo { get; set; } = "";
    public DateTime OrderDate { get; set; }
    public string Industry { get; set; } = "";
    public string Customer { get; set; } = "";
    public string Status { get; set; } = "";
    public string Priority { get; set; } = "";
    public decimal Quantity { get; set; }
    public decimal Amount { get; set; }
    public event PropertyChangedEventHandler? PropertyChanged;
}
```

---

## 3. 常用属性与默认值速查表

> **新手最常见疑问**：“为什么我装上控件后点表头不能排序、双击不能编辑、按 Ctrl 不能多选？”\
> 因为安全优先，**编辑、排序、筛选、复制粘贴、多选、合并、数据验证默认关闭**，按业务需要把对应开关设为 `True` 即可；而**表格设置、列管理、布局记忆、拖列、调宽与 Ctrl+F 查找默认开启**，开箱即用：

| 属性 | 默认值 | 作用说明 |
| --- | --- | --- |
| `ItemsSource` | `null` | 统一数据源：支持 `List<T>`、`ObservableCollection<T>`、`DataTable.DefaultView`、`ColumnarSheetTable` 以及分页数据源 `ISheetDataSource`（如 `PagedSheetDataSource`） |
| `Columns` | 空集合 | 统一的列与表头定义集合（`SheetColumnCollection`），同时支持单级列与多级分组表头；留空时自动根据属性生成列 |
| `Theme` | `Dark` | 内置主题：`Dark`（深色） / `Light`（浅色）；支持通过 `SpreadsheetVisual.DefaultTheme` / `SetGlobalTheme(...)` / `ToggleGlobalTheme()` **全局一键切换** |
| `IsReadOnly` | **`True`** | 整表只读；需要格内编辑、粘贴、拖拽填充时设为 **`False`** |
| `IsSelectionEnabled` | **`True`** | 是否允许选中行/单元格；展示型表格设为 **`False`** 后点击不出现高亮选区，不影响滚动、排序、筛选与自定义右键菜单 |
| `WheelMovesSelection` | **`True`** | 鼠标滚轮是否直接等效键盘 `↑/↓` 切换选中行并自动滚动保持选中项始终在可见区内（永不滚出视图外）；设为 `False` 可切回仅滚动视口 |
| `HorizontalContentAlignment` / `VerticalContentAlignment` | `null` / `null` | 整表内容对齐总开关：一处配置同时作用于表头、数据单元格与底部汇总行（单列 / `RowStyle` / `ColumnHeaderStyle` / `SummaryRowStyle` 显式配置优先级更高） |
| `Items` | 只读集合 | 零开销 DataGrid 兼容视图属性（支持 `Items.Count`、`Items[i]`、`IndexOf`、`foreach`、`Items.Refresh()` 以及 `Mode=OneWayToSource` 绑定到 ViewModel） |
| `ScrollIntoView(item / rowIndex)` | 方法 | DataGrid 同名兼容方法，O(1) 仅调整纵向视口将指定数据对象或行索引滚入可见区，不扰动当前横向滚动位置 |
| `CanUserSortColumns` | **`False`** | 点击列头排序；设为 `True` 开启（支持 Shift 多列排序） |
| `CanUserFilterColumns` | **`False`** | 右键叶列表头菜单中显示「筛选此列」；设为 `True` 开启 |
| `CanUserFind` | `True` | `Ctrl+F` 按列悬浮查找（包含匹配、区分大小写、上下循环） |
| `CanUserCopyPaste` | **`False`** | 允许 `Ctrl+C` / `Ctrl+V` 并在数据行右键菜单中显示「复制/粘贴」（设为 `False` 时彻底从菜单移除） |
| `ColumnHeaderContextMenu` / `RowContextMenu` | `null` | 自定义列头/数据行右键菜单（支持标准 `<ContextMenu>` 与自定义子类，亦支持 `<sheet:SpreadsheetVisual.ContextMenu>` 及 `Style` Setter）；内置项按开关自动合并，标准 `<ContextMenu>` 自动跟随深/浅色主题 |
| `ColumnWidth` / 列 `Width` | `Auto` | 采用 WPF 原生 `DataGridLength`，支持像素、`Auto`、星号比例 `*` / `2*` / `100*` 混排并按窗口宽度自适应；放得下时自动隐藏横向滚动条 |
| `SelectionMode` | `Extended` | 统一选择模式（对标 WPF `DataGrid`）：`Extended` 支持 `Ctrl` 跳选 / `Shift` 连选多行及矩形选择（通过 `SelectedItems` 读取）；`Single` 仅单选 |
| `SelectedIndex` / `SelectedItem` | `-1` / `null` | 当前选中行（默认不选中；需要加载后自动选首行可设 `SelectedIndex="0"`） |
| `FrozenColumnCount` | `0` | 左侧固定列数量（横向滚动时保持不动） |
| `ShowRowNumbers` | `False` | 是否在最左侧显示自动行号列 |
| `IsUndoEnabled` / `UndoLimit` | `True` / `50` | 编辑/粘贴/填充/手动合并的多步撤销（`Ctrl+Z`）与重做（`Ctrl+Y`） |
| `IsAutoMergeEnabled` | **`False`** | 开启按列 `MergePolicy` 自动合并相邻同值 |
| `CanUserMergeCells` | **`False`** | 开启右键框选手动合并、`CellMergesSource`、`CellMergeRules` 与 `ConfigureCellMerges` |
| `CellMergeRules` | `null` | **MVVM 可绑定合并规则**（通过 `SheetCellMergeRules.Create<T>(...)` / `Create(...)` 构造，支持条件合并、二维 Grid 与四则运算显示，设为 `null` 即清除） |
| `MergeKeyPath` | `""` | 可选：固定合并跟踪的行主键字段（如 `OrderNo`）；**更推荐直接在主键列上设置 `SheetColumn.IsRowKey = true`**（免手写字符串、享完整重构与智能提示），未设置 `MergeKeyPath` 时自动回退到 `IsRowKey` 列 |
| `CanUserOpenTableSettings` | **`True`** | 在**列头右键菜单**提供「表格设置...」入口（字号、行高、表头/数据/汇总三区对齐、冻结列、拖列/调宽开关与列管理），支持实时预览、取消回滚与自动持久化 |
| `CanUserHideColumns` | **`True`** | 允许用户在「表格设置 → 列管理」中勾选显隐与重置列序；设为 `False` 时自动隐藏「列管理」页签 |
| `SaveTableSettings` | **`True`** | 自动按页面类型与 `x:Name`（单表页免取名；同页多表强制 `x:Name` 或 `SettingsKey`，编译期报 `LE0001`）记忆表格设置、列顺序与显隐 |
| `IsDataValidationEnabled` | **`False`** | 开启 WPF 标准数据验证（`ValidationRules` / `INotifyDataErrorInfo` / `IDataErrorInfo` / `DataRow.SetColumnError` / `CellValidating`），悬停气泡 + 红框/红三角指示 |
| `SummaryCalculator` | `null` | **MVVM 强类型汇总计算器**（`SummaryCalculator="{Binding ...}"`，支持 XAML 智能提示、F12 跳转与零装箱后台计算） |
| `SummaryRequested` | 事件 | **Code-Behind 标准 WPF 事件**（XAML 敲 `SummaryRequested=` 按 `Tab` 自动生成处理方法，支持同步赋值 `e.SummaryItem` 或 `e.CalculateInBackground(...)`） |
| `SummaryItem` | `null` | 底部汇总行数据对象（若配了 `SummaryCalculator`、`SummaryRequested` 或列 `SummaryType` 则自动显示，也可手动绑定覆盖） |
| `IsFilterIndexEnabled` | `False` | 可选查询索引，适合数十万行以上反复切换等值/范围筛选 |

---

## 3.1 主题切换（全局主题 / 单表主题）

LightExcel 内置 `Dark`（藏蓝深色，默认）和 `Light`（浅色）两套零动画、全冻结画刷主题，提供**一行代码全局切换**与**单表独立覆盖**两种方式，且对滚动/渲染热路径**零性能损耗**：

```csharp
using LightExcel.Controls;

// 1. 全局默认主题：启动时在 App.OnStartup 设置一次，全应用所有未单独指定 Theme 的表格自动生效
SpreadsheetVisual.DefaultTheme = SpreadsheetTheme.Light;

// 2. 运行时一键全局切换（所有已打开页面中的表格实时同步，未打开页面加载时自动同步）
SpreadsheetVisual.ToggleGlobalTheme();

// 3. 若要强制覆盖已显式写死 Theme="Dark" 的旧页面（仍保留数据绑定）
SpreadsheetVisual.SetGlobalTheme(SpreadsheetTheme.Light, overrideExplicit: true);

// 4. 订阅全局主题变更，方便同步宿主窗口/工具栏配色
SpreadsheetVisual.DefaultThemeChanged += (_, theme) => { /* 同步宿主 UI */ };

// 5. 单表独立切换
Sheet.Theme = SpreadsheetTheme.Light;
Sheet.ToggleTheme();
```

- **优先级规则**：`{Binding}` 绑定 > 单表显式 `Theme="..."` / 表格设置中手动选择的主题 > `SpreadsheetVisual.DefaultTheme`（全局默认）。
- **零泄漏保证**：已加载表格通过弱引用注册并在 `Unloaded` 时确定性注销，不会阻止页面回收。
- **XAML 全局样式写法**（可选）：也可以在 `App.xaml` 中用 `<Style TargetType="sheet:SpreadsheetVisual"><Setter Property="Theme" Value="Light"/></Style>` 统一指定默认主题。

---

## 4. 统一 `Columns`（单级 / 多级表头）、列格式与冻结列

自 **`v3.1.97`** 起，单级表头与多级表头彻底统一为唯一的 **`Columns`** 属性（`SheetColumnCollection`），支持最多 **16 层**自动跨行跨列合并；纯单级列零额外开销，支持 **后台代码 / MVVM 绑定 / XAML 内联** 三种写法：

### 方式 1：后台代码 / MVVM（`new SheetColumn { ... }` + `.AddGroup(...)`，`.NET Framework 4.8` 与 `.NET 8+` 通用）

```csharp
// MVVM 绑定（Columns="{Binding OrderColumns}"）或直接操作 Sheet.Columns（批量改动可用 BeginUpdate()）
using (Sheet.Columns.BeginUpdate())
{
    Sheet.Columns.Clear();
    Sheet.Columns
        .Add(new SheetColumn { BindingPath = "OrderNo", Header = "订单号", Width = 140, IsReadOnly = true, CanUserHide = false })
        .Add(new SheetColumn { BindingPath = "OrderDate", Header = "订单日期", Width = 110, StringFormat = "{0:yyyy-MM-dd}" })
        .AddGroup("订单信息", g => g
            .AddGroup("客户资料", sub => sub
                .Add(new SheetColumn { BindingPath = "CustomerCode", Header = "客户编码", Width = 96 })
                .Add(new SheetColumn { BindingPath = "CustomerName", Header = "客户名称", Width = 140 }))
            .AddGroup("订单执行", sub => sub
                .Add(new SheetColumn { BindingPath = "DeliveryDate", Header = "交货日期", Width = 110, StringFormat = "{0:yyyy-MM-dd}" })
                .Add(new SheetColumn { BindingPath = "Amount", Header = "订单金额", Width = 110, StringFormat = "N2", HorizontalContentAlignment = HorizontalAlignment.Right })));
}
```

> 也支持直接按平铺路径写 `new SheetColumn { HeaderGroup = "订单信息/客户资料", Header = "客户编码", ... }`（相邻同路径列自动合并分组，不会影响 `Header` 中的斜杠如 `M/min`）。

### 方式 2：XAML 内联（`<sheet:SheetColumn>` / `<sheet:SheetColumnGroup>` / `HeaderGroup="A/B"`）

```xml
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}" FrozenColumnCount="2">
    <sheet:SpreadsheetVisual.Columns>
        <sheet:SheetColumn Header="订单号" BindingPath="OrderNo" Width="140" IsReadOnly="True" />
        <sheet:SheetColumnGroup Header="订单信息">
            <sheet:SheetColumnGroup Header="客户资料">
                <sheet:SheetColumn Header="客户编码" BindingPath="CustomerCode" Width="96" />
                <sheet:SheetColumn Header="客户名称" BindingPath="CustomerName" Width="140" />
            </sheet:SheetColumnGroup>
            <sheet:SheetColumn Header="订单金额" BindingPath="Amount" Width="110" StringFormat="N2" />
        </sheet:SheetColumnGroup>
        <!-- 也可直接平铺用 Group 路径声明分组 -->
        <sheet:SheetColumn Header="备注" BindingPath="Remark" HeaderGroup="扩展/其他" Width="120*" />
    </sheet:SpreadsheetVisual.Columns>
</sheet:SpreadsheetVisual>
```

- 左侧固定列：`<sheet:SpreadsheetVisual FrozenColumnCount="2" ... />`。
- `Width` 采用 WPF 原生 `DataGridLength`（C# 支持隐式 `double` 如 `Width = 140`），支持 `*`、`2*`、`100*` 星号比例列宽与像素/`Auto` 混排，自动响应窗口缩放且所有列放得下时自动隐藏横向滚动条。
- **自定义右键菜单（表头与数据行）**：直接配标准 WPF `<ContextMenu>`（`ColumnHeaderContextMenu`、`RowContextMenu`、标准 `<sheet:SpreadsheetVisual.ContextMenu>` 或 `ColumnHeaderStyle` / `RowStyle` 中的 `ContextMenu` Setter），系统自动按开关把启用的内置项（`筛选此列`/`列设置`/`复制`/`粘贴`/`合并单元格`）用分隔线合并在顶部，关闭开关即自动移除，并为标准 `<ContextMenu>` 自动套用当前深/浅色主题；推荐直接在 `MenuItem` 上使用极简扩展 **`CommandParameter="{sheet:SelectedRow}"`**（单行）或 **`CommandParameter="{sheet:SelectedRows}"`**（多行强类型快照 `List<T>`），绑定 `ColumnarSheetTable<T>` 时自动物化为实体 `T`；也可通过 `RightClickedColumn` / `RightClickedRowIndex` / `RightClickedItem` 或 `ColumnHeaderContextMenuOpening` / `RowContextMenuOpening` 动态控制。

---

## 5. 排序、表头筛选、代码筛选、查找与底部实时汇总行

### 5.1 代码筛选与排序

```csharp
using System.ComponentModel;
using LightExcel.Queries;

// 组合筛选：状态 == "已完成" 且 金额 >= 10000
await Sheet.ApplyFilterAsync(SheetFilter.And(
    SheetFilter.Equal("Status", "已完成"),
    SheetFilter.GreaterThanOrEqual("Amount", 10000m)));

// 清除筛选
await Sheet.ClearFilterAsync();

// 代码按列排序（按列索引）
Sheet.SortColumn(columnIndex: 1, ListSortDirection.Descending);
```

### 5.2 底部实时汇总行（v3.1.94+ 双层零装箱架构）

**第 1 层 · 声明式列汇总（零 C# 代码）**：在列上直接设置 `SummaryType`（`Count`/`Sum`/`Average`/`Min`/`Max`/`CountDistinct`）、`SummaryFormat` 或 `SummaryText`，列式表自动走零装箱原生聚合：

```xml
<sheet:SheetColumn Header="订单号" BindingPath="OrderNo" SummaryText="合计" />
<sheet:SheetColumn Header="金额"   BindingPath="Amount"  SummaryType="Sum" SummaryFormat="合计 {0:N2}" />
```

**第 2 层 · 零装箱 `SheetViewContext` 视图汇总（完整智能提示，支持 MVVM 绑定与 Code-Behind 事件）**：
默认后台线程执行，22,000 行列式表 6 项聚合仅 **~5 ms**，0 装箱 0 实体分配（`List<T>`/`DataView` 无缝兼容）：

```xml
<!-- MVVM 推荐：绑定强类型计算器（配合 d:DataContext 完整 XAML 属性提示 + F12 跳转） -->
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}"
                         SummaryCalculator="{Binding OrdersSummary}" />

<!-- Code-Behind 推荐：标准 WPF 事件（敲 = 直接按 Tab 生成签名） -->
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}"
                         SummaryRequested="Sheet_SummaryRequested" />
```

```csharp
using LightExcel.Controls;

// 方式 A（MVVM ViewModel）：零装箱 SheetViewContext + 完整 C# 智能提示
public SheetSummaryCalculator OrdersSummary { get; } =
    SheetSummaryCalculator.Create((view, token) => view.RowCount == 0 ? null : new
    {
        OrderNo = $"共 {view.RowCount:N0} 条",
        Amount  = $"合计 {view.SumDecimal("Amount", token):N2}",
        Status  = $"已完成 {view.CountWhere("Status", "已完成", token):N0} 条"
    });

// 方式 B（Code-Behind 事件）：同步赋值 e.SummaryItem，或调用 e.CalculateInBackground 放后台执行
private void Sheet_SummaryRequested(object? sender, SheetSummaryRequestedEventArgs e)
{
    e.CalculateInBackground((view, token) => view.RowCount == 0 ? null : new
    {
        OrderNo = $"共 {view.RowCount:N0} 条",
        Amount  = $"合计 {view.SumDecimal("Amount", token):N2}"
    });
}
```

---

## 6. 整行条件着色（`RowStyle`）与单列条件着色（`ColumnStyles`）

整行着色使用标准 WPF `RowStyle`（支持 `Foreground`、`Background`（纯色/半透明/线性渐变）、`Height`、`FontSize`、`FontWeight`、`HorizontalAlignment` / `HorizontalContentAlignment`、`VerticalAlignment` / `VerticalContentAlignment`、`ContextMenu` 及 `DataTrigger` / `MultiDataTrigger`，均编译为纯 CLR 委托零探测执行；其余标准 WPF Setter / UI 触发器如 `Padding`、`BorderThickness`、`IsMouseOver` 等自动温和忽略不抛异常）；单列条件着色支持 **XAML `ColumnStyles`** 和 **C# 链式写法**（命中时覆盖 `RowStyle`，未命中自动回退）：

```csharp
// 方式 1：在定义列时直接链式配单列着色
var statusCol = new SheetColumn { BindingPath = "Status", Header = "订单状态" };
statusCol.WhenValue("已完成", foreground: "#22C55E")
         .WhenValue("待排产", foreground: "#FF4D6D", background: "#26FF4D6D")
         .When<OrderItem>(o => o.Amount > 50000m, foreground: "#FACC15");
Sheet.Columns.Add(statusCol);

// 方式 2：对已存在的列通过 Sheet.ColumnStyles.ForColumn(...) 随时配置（支持字段名或中文列标题）
Sheet.ColumnStyles.ForColumn("订单状态")
    .Align(HorizontalAlignment.Center)
    .WhenValue("生产中", foreground: "#FB923C");
```

XAML 写法参见上方第 2 节中的 `<sheet:SpreadsheetVisual.ColumnStyles>`。

---

## 7. 编辑、整行多选、复制粘贴与撤销重做

```xml
<sheet:SpreadsheetVisual x:Name="Sheet"
                         ItemsSource="{Binding Orders}"
                         SelectedItems="{Binding SelectedOrders, Mode=OneWayToSource}"
                         IsReadOnly="False"
                         CanUserCopyPaste="True"
                         IsUndoEnabled="True" />
```

- **编辑**：双击单元格或按 `F2` 进入格内编辑，`Enter` 提交、`Esc` 取消；只读列（`c.IsReadOnly = true`）不可编辑但仍可复制；当拖拽填充扫过只读列时自动显示禁止光标（`No`）与斜纹屏蔽预览，松手或双击/`Delete` 只读格时就地弹出轻量提示说明原因。
- **多选**：`Ctrl` 单击跳选、`Shift` 连选、`Ctrl+A` 全选；直接读取 `SelectedOrders`（或 `Sheet.SelectedItems`）拿到真实业务对象。
- **复制粘贴 & 撤销**：`Ctrl+C` / `Ctrl+V` 支持矩形多格粘贴与 Excel 互贴，`Ctrl+Z` / `Ctrl+Y` 支持最多 50 步撤销重做。

### 7.1 WPF 标准数据验证（`INotifyDataErrorInfo` / `IDataErrorInfo` / `ValidationRule` / `CellValidating`）

将 `IsDataValidationEnabled="True"` 打开即可启用全套 WPF 标准数据验证（默认 `False`，关闭时零开销、不改变原像素行为）：

```xml
<sheet:SpreadsheetVisual x:Name="Sheet"
                         ItemsSource="{Binding Orders}"
                         IsReadOnly="False"
                         IsDataValidationEnabled="True"
                         ValidationIndicatorStyle="Both"
                         CellValidating="Sheet_CellValidating" />
```

- **写入前拦截（硬校验）**：支持 `CellValidating` 事件（拿到转换后的强类型 `ProposedValue` 与操作来源 `Edit` / `Paste` / `Fill` / `Widget` / `Clear` / `Programmatic`，设置 `e.ErrorMessage = "..."` 或 `e.Cancel = true` 即拦截）以及标准 `Binding.ValidationRules`（`RawProposedValue` 与 `ConvertedProposedValue` 两阶段）；粘贴与拖拽填充自动整块预检，任意格不通过即整块拒绝并指出具体行列号；`Ctrl+Z` 撤销/重做自动跳过验证。
- **写入后与持久模型错误（软校验 / 异步校验）**：自动订阅当前可见行的 `INotifyDataErrorInfo.ErrorsChanged`（后台线程触发自动切回 UI 线程合并节流，滚出可见区自动退订零泄漏），同时原生支持 `IDataErrorInfo` 与 `DataTable` 的 `DataRow.SetColumnError(...)`（修改后可调 `RefreshValidationErrors()` 立即刷新）。
- **列式表与自定义数据源**：支持 `SetCellError(row, col, message)` / `ClearCellErrors()` / `ValidationErrorProvider` 回调，与对象模型共用同一套独立验证覆盖层（红框 `Border` / Excel 右上角红三角 `CornerTriangle` / 组合 `Both`）与鼠标悬停错误提示 ToolTip，全面覆盖普通列、冻结列、合并单元格与格内控件列；提供 `HasValidationErrors` 只读属性、`GetCellErrors(row, col)` 与 `ValidationErrorsChanged` 事件。

---

## 8. 数据区合并全指南（自动合并 / 多行多列代码合并 / 二维 Grid / 加减乘除计算）

LightExcel 提供三套互补合并方式，**只改显示和合并导出值，绝不修改底层明细数据**：

### 8.1 单列自动合并（适合 10 万～1000 万行大表秒开即滚）

在列上配置 `MergePolicy`（支持按上级列分组 `WithinParentGroup`），再打开 `IsAutoMergeEnabled="True"`：

```csharp
Sheet.Columns
    .Add(new SheetColumn
    {
        BindingPath = "OrderDate",
        Header = "订单日期",
        StringFormat = "{0:yyyy-MM-dd}",
        MergePolicy = SheetMergePolicy.SameValue,
        MergeComparison = SheetMergeComparison.DisplayText // 按格式化后的日期合并
    })
    .Add(new SheetColumn
    {
        BindingPath = "Customer",
        Header = "客户名称",
        MergePolicy = SheetMergePolicy.WithinParentGroup,
        MergeParentPath = "OrderDate" // 仅在相同订单日期组内合并，绝不跨组
    });
```

### 8.2 MVVM 绑定与代码流式多行 × 多列合并、二维智能矩形与加减乘除显示（推荐）

支持 **MVVM 零后台绑定**（`CellMergeRules="{Binding MergeRules}"` + `SheetCellMergeRules.Create<T>(...)`）与 **Code-Behind**（`Sheet.ConfigureCellMerges<T>(...)`），两者共用同一套流式规则构建器（无泛型版本 `SheetCellMergeRules.Create(...)` / `Sheet.ConfigureCellMerges(...)` 适合 `DataTable` / `ColumnarSheetTable`），列名同时支持 **`ColumnKey`、`BindingPath` 与中文列标题**：

```xml
<!-- MVVM 纯绑定：后台 .xaml.cs 零合并代码 -->
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}"
                         Columns="{Binding OrderColumns}"
                         CellMergeRules="{Binding MergeRules}" />
```

```csharp
using LightExcel.Models;

// MVVM：在 ViewModel 中直接构造并赋值（支持 o => o.字段 强类型智能提示，也兼容字符串列名；设为 null 即清除）
MergeRules = SheetCellMergeRules.Create<OrderItem>(m => m
    // ① 精确按行号 + 属性表达式/起止列合并多行×多列矩形块
    .Merge(startRow: 3, rowCount: 5, o => o.Industry, o => o.Customer)
    .MergeSpan(startRow: 10, rowCount: 3, o => o.Industry, o => o.Customer)

    // ② 按业务主键精准合并（排序/筛选/切页后依然追踪原订单）
    .Key(o => o.OrderNo)
    .MergeKeys(["SO-001", "SO-002"], o => o.Industry, o => o.Customer)

    // ③ 上下条件满足时合并，并直接显示加减乘除结果
    //    内置：Sum / Subtract / Multiply / Divide(除0安全占位) / Average / Min / Max / Count
    .Column(o => o.Quantity)
        .FromRow(0)                                   // 可选：限定起始行或 .RowRange(start, count)
        .WhenSame(o => o.Industry)                    // 或 .When((prev, cur) => ...)
        .Sum(format: "N0")

    // ④ 多列联动：同一分组条件控制多列，每列独立选择原文 / 四则运算 / 自定义公式
    .WhenSame(o => o.Industry, g => g
        .Merge(o => o.Customer)
        .Merge(o => o.Amount).Compute(rows => $"小计 {rows.Sum(r => r.Amount):N2}"))

    // ⑤ 同行跨多列横向合并（如小计行，或两列值相等直接横向合并）
    .Columns(o => o.OrderNo, o => o.Industry, o => o.Customer)
        .WhenRow(o => o.Status == "小计")
        .Compute(rows => $"小计：{rows[0].Industry}")
    .Columns(o => o.Industry, o => o.Customer)
        .WhenColumnsEqual()                           // 同行多列值相等自动横向合并

    // ⑥ 二维多列区域横纵同值智能矩形合并（自动按横向优先/纵向优先对齐，绝不出现梯形或 L 形）
    .Grid(o => o.Industry, o => o.Customer, o => o.Status)
        .Direction(SheetMergeDirection.HorizontalFirst) // 或 SheetMergeDirection.VerticalFirst
);

// 清除规则（MVVM）：MergeRules = null;
// Code-Behind 写法：Sheet.ConfigureCellMerges<OrderItem>(m => ...); / Sheet.ClearConfiguredCellMerges();
```

> **冲突与防梯形保障**：
> - 多条规则按书写顺序**从上到下优先占坑**；低优条件规则扫到高优块边界时会**自动截断分段**（保留上下合法区间），绝不会出现梯形/L 形或整段误丢弃；
> - 带计算结果的合并块支持 `Ctrl+F` 直接搜计算结果，自动阻止误编辑覆盖明细；若自定义 `.Compute(...)` 抛出异常，格子安全显示 `#ERR` 并记录在 `Sheet.CellMergeError`，不崩溃界面。

### 8.3 点对点单次合并 / 取消（支持按列名 + 聚合）

```csharp
// 把第 0~2 行的 Quantity 列合并并直接显示平均值（单步可撤销）
Guid id = await Sheet.MergeCellsAsync(startRow: 0, rowCount: 3, column: "Quantity", aggregate: SheetMergeAggregate.Average);

// 取消指定合并或全部手动合并
await Sheet.UnmergeCellsAsync(id);
await Sheet.ClearCellMergesAsync();
```

### 8.4 合并单元格全局样式与单块独立覆盖（v3.0.5）

通过控件级 `MergedCellStyle` 一次统一控制**所有合并单元格**（手动合并 / 自动合并 / 声明式合并 / 代码合并）的字体大小、字体颜色、背景颜色、加粗与上下左右对齐；同时在 `ConfigureCellMerges` / `MergeCellsAsync` 中可为任意单个合并规则单独覆写其中任意属性：

```xml
<!-- 全局合并样式（XAML 直接写或 MVVM 绑定均可） -->
<sheet:SpreadsheetVisual x:Name="Sheet" ItemsSource="{Binding Orders}" CanUserMergeCells="True">
    <sheet:SpreadsheetVisual.MergedCellStyle>
        <sheet:SheetMergedCellStyle FontSize="14"
                                    Foreground="#FFD700"
                                    Background="#1E3A5F"
                                    FontWeight="Bold"
                                    HorizontalContentAlignment="Center"
                                    VerticalContentAlignment="Center" />
    </sheet:SpreadsheetVisual.MergedCellStyle>
</sheet:SpreadsheetVisual>
```

```csharp
// 代码合并单独设置（只覆写传入的属性，未设置的自动回退到全局 MergedCellStyle，绝不冲突）
Sheet.ConfigureCellMerges<OrderItem>(m =>
{
    // ① 没写样式 -> 完全沿用全局 MergedCellStyle
    m.Merge(0, 3, "CustomerCode", "DeliveryDate");

    // ② 只改背景色（支持 Brush、Color 或十六进制字符串如 "#ef84e4"）-> 字号、前景色、加粗、对齐继续沿用全局
    m.Merge(3, 3, "CustomerCode", "DeliveryDate")
        .Background("#ef84e4");

    // ③ 独立设置字号、颜色、取消加粗、靠右贴底 -> 背景色继续沿用全局
    m.Merge(6, 3, "CustomerCode", "DeliveryDate")
        .FontSize(16)
        .Foreground("#86efac")
        .Bold(false)
        .Align(HorizontalAlignment.Right, VerticalAlignment.Bottom)
        .DisplayText("重点汇总");
});
```

> **逐属性无冲突回退顺序**：单块代码样式 → 全局 `MergedCellStyle` → 列样式（`SheetColumn`）→ 表格默认样式。

### 8.5 标准 WPF 零开销控件列、异步图片列与自定义 `<DataTemplate>` 模板列

完全对齐标准 WPF `DataGrid` 的列写法，内置 8 类零开销自绘列：`SheetTextColumn`、`SheetButtonColumn`、`SheetCheckBoxColumn`、`SheetComboBoxColumn`、`SheetDatePickerColumn`、`SheetToggleSwitchColumn`、`SheetProgressBarColumn`、`SheetImageColumn`（支持 `byte[]` / `string` 路径 / `Uri` / `ImageSource` 异步解码缓存、悬停放大预览与 XLSX/WPS 嵌图回环），以及全面开放的 `SheetTemplateColumn`：
- 常见按钮/勾选/下拉/日期/开关/进度条模板在加载时一次性编译为底层 `DrawingVisual` 自绘指令（**0 真实控件、百万行滚动依然 600+ FPS**）；
- 含任意自定义 WPF 控件（如 `Slider`、`Border` 徽章、自定义 UserControl 等）的 `<DataTemplate>` 自动启用**视口虚拟化容器池**，只为当前可见行按需挂载并回收复用；
- 全部控件列均支持与单元格合并、深浅主题自动换肤以及 XLSX 样式/数据验证/条件格式/嵌图导出无缝联动。

```xml
<sheet:SpreadsheetVisual x:Name="Sheet" ItemsSource="{Binding Orders}" IsReadOnly="False">
    <sheet:SpreadsheetVisual.Columns>
        <sheet:SheetTextColumn Header="订单号" Binding="{Binding OrderNo}" Width="120" />
        <sheet:SheetImageColumn Header="版面图" Binding="{Binding PreviewImage}" Width="72" />
        <sheet:SheetCheckBoxColumn Header="勾选" Binding="{Binding IsActive}" Width="65" AccentColor="#ef84e4" />
        <sheet:SheetToggleSwitchColumn Header="排产" Binding="{Binding AutoSchedule}" Width="90" OnText="开" OffText="关" />
        <sheet:SheetComboBoxColumn Header="状态" SelectedItemBinding="{Binding Status}"
                                   ItemsSource="{Binding StatusOptions}" Width="110" />
        <sheet:SheetDatePickerColumn Header="交期" Binding="{Binding DeliveryDate}" Width="120" />
        <sheet:SheetProgressBarColumn Header="完工率" Binding="{Binding Progress}" Width="120" AccentColor="#22c55e" />
        <sheet:SheetButtonColumn Header="详情" ButtonText="查看" Width="76"
                                 Command="{Binding DataContext.ViewCommand, RelativeSource={RelativeSource AncestorType=Window}}" />
        <sheet:SheetTemplateColumn Header="操作" Width="170">
            <sheet:SheetTemplateColumn.CellTemplate>
                <DataTemplate>
                    <StackPanel Orientation="Horizontal">
                        <Button Content="编辑"
                                Command="{Binding DataContext.EditCommand, RelativeSource={RelativeSource AncestorType=Window}}"
                                CommandParameter="{Binding}" />
                        <Button Content="删除" Background="#ef84e4" Foreground="White"
                                Command="{Binding DataContext.DeleteCommand, RelativeSource={RelativeSource AncestorType=Window}}"
                                CommandParameter="{Binding}" />
                    </StackPanel>
                </DataTemplate>
            </sheet:SheetTemplateColumn.CellTemplate>
        </sheet:SheetTemplateColumn>
    </sheet:SpreadsheetVisual.Columns>
</sheet:SpreadsheetVisual>
```

---

## 9. 内置「表格设置...」、列管理与布局记忆

自 `v3.1.55–v3.1.74` 起，`CanUserOpenTableSettings`、`CanUserHideColumns` 与 `SaveTableSettings` **默认均为 `True`**，开箱即用：

```xml
<!-- 单表页面：无需额外配置，自动按页面类型保存与恢复 -->
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}"
                         Columns="{Binding OrderColumns}" />

<!-- 同一页面存在 2 个及以上表格控件时：必须为每个表格设置唯一 x:Name（或 SettingsKey），否则编译期报 LE0001 -->
<sheet:SpreadsheetVisual x:Name="OrdersSheet" ItemsSource="{Binding Orders}" />
<sheet:SpreadsheetVisual x:Name="DetailSheet" ItemsSource="{Binding Details}" />
```

- **单一列头右键入口**：右键列头点击「**表格设置...**」打开统一皇家蓝/浅色 Apple 风格无阴影弹窗（数据行与汇总行右键保持纯净），包含：
  - **排版与样式**：按 **「全部统一 / 表头区 / 数据区 / 汇总行」** 调节字号、行高与水平/垂直对齐（多级表头下自动区分「叶表头 / 上层分组 / 指定单列」）；在「全部统一 → 视图布局」中支持调节冻结列数以及「拖拽调整列顺序」「拖拽调整列宽」开关。
  - **列管理**：搜索列、勾选显隐、Apple 物理浮起卡片拖拽排序、按分区批量配置单列对齐与一键重置列序。
- **按需显隐零误导**：关闭 `CanUserHideColumns` 自动隐藏「列管理」页签；未配置汇总行的表格自动隐藏「汇总行」分区；已隐藏的列自动从「指定单列」对齐下拉框中移除。
- **同页多表严格防串（`LE0001` / `LE0002`）**：单表页面可不写 `x:Name`（兼容按钮列、模板列及无绑定列）；同一 XAML 页面（含 `TabControl` 不同页签）出现多个表格且开启记忆时，由内置 MSBuild 任务 + Roslyn 分析器 + 运行期校验强制要求设置唯一 `x:Name`（或 `SettingsKey`），如不需要记忆可显式设 `SaveTableSettings="False"`。
- **内存布局缓存 + 异步落盘 + 首帧前应用（v3.1.87+）**：布局配置常驻进程内存并写穿异步落盘，支持 `FileSystemWatcher` 外部感知；切页或打开时在首帧前（`DataBind`）同步生效零跳变。可在 `App.OnStartup` 调用 `SpreadsheetVisual.PreloadTableSettings()` 启动静默预热；配合 `SpreadsheetVisual.DefaultTheme` / `SetGlobalTheme(...)` / `ToggleGlobalTheme()` 一键切换全局深浅主题。
- **禁止隐藏关键列 & 代码读写**：在列上设 `c.CanUserHide = false`；代码侧提供 `OpenTableSettings()`、`GetTableSettings()`、`ApplyTableSettings(...)`、`ResetTableSettings()` 与 `TableSettingsChanged` 事件。

---

## 10. Excel (`.xlsx`) 与 CSV 高速导入导出

安装 `LightExcel.DataExchange` 后采用零 DOM 分块直写 UTF-8 XML 流式引擎：
- **零 DOM 样式还原（`XlsxStyleMode`）**：默认 `LightPrint`（浅色打印友好底 + 保留 `RowStyle`/`ColumnStyles` 业务条件着色，自动保证白底可读对比度，浅色主题下等价于 1:1 还原）；设为 `MatchView` 可 **1:1 严格还原深/浅色完整页面主题**（含表头、斑马纹、网格边框、对齐、半透明色 Porter-Duff 混色）；设为 `None` 走纯数据极限通道。同步自动输出 `<cols>` 列宽、行高、日期/数字 `StringFormat`（消除日期 `####`）与冻结窗格（`FreezePanes`）。10 万行 × 20 列（200 万格）带条件着色流式导出仅约 **1.07 s**（`styles.xml` 去重后仅几十个 `cellXfs`）；
- **数据合并默认关闭**：`CellMergeMode` 默认 `Flat`（平铺全数据，方便二次筛选透视），需要导出数据合并时显式传 `CellMergeExportMode.CurrentView`；
- **6 类语义控件列「可编辑导出 + 无损回环导入」（`v3.1.33`）**：
  - **下拉列（`SheetComboBoxColumn`）**：写入 Excel 原生 `<dataValidation type="list">` 下拉列表（`IncludeDataValidations = true`），点击单元格即可下拉改选；
  - **日期列（`SheetDatePickerColumn`）**：自动 `yyyy-mm-dd` 格式 + Excel 原生日期校验；
  - **勾选框列（`SheetCheckBoxColumn`）**：默认导出 `☑`/`☐` + **原生下拉列表**（点击即可切换，不用手打符号）+ **实时 `<dxf>` 条件格式**（Excel 内切换即刻变色）；`ImportAsync` 自动将 `☑`/`☐` 还原回 `bool`；
  - **开关列（`SheetToggleSwitchColumn`）**：有 `OnText`/`OffText` 时导出 `开`/`关` + **原生下拉列表** + **实时 `<dxf>` 绿/灰变色**；`ImportAsync` 自动按列 `OnText`/`OffText` 还原回 `bool`；
  - **进度条列（`SheetProgressBarColumn`）**：Excel 原生 `<dataBar>` 数据条 + 加粗 `0"%"`（Excel 内修改数字进度条实时伸缩，导入无损还原数值）；
  - **图片列（`SheetImageColumn`）**：默认真图嵌入单元格（`IncludeImages = true`，上限 `MaxEmbeddedImages = 2000`），按 SHA256 去重；导入时（`ImportImages = true`）同时支持从 **Excel `DrawingsPart` 锚定图**与 **WPS `xl/cellimages.xml`（`=DISPIMG`）**读取替换后的新图片并写入 `byte[]` / `ImageSource` 绑定属性（无绑定静态图列导入自动跳过）；
  - **按钮列 & 无绑定模板列**：默认自动排除（`ExcludeActionColumns = true`），重新 `ImportAsync` 自动兼容缺失的操作列，无 `ColumnCountMismatch`。
- **百万行开箱导出**：120 万行 × 20 列（2,400 万格）XLSX 导出约 **6.86 s**；100 万行 × 20 列 CSV 导出约 **1.7–3.2 s**；
- **超 104.8 万行自动多 Sheet 拆分**：XLSX 导出行数超过 Excel 单表上限（1,048,576 行）时，自动拆分为 `Sheet1`、`Sheet1_2`、`Sheet1_3`… 并在每张表重复表头与按页裁剪合并块，不再报行上限错误；
- **百万行开箱导入**：默认 `FileImportOptions` 上限已支持 **200 万行 / 1 亿单元格**（100 万行 × 20 列 CSV 默认导入约 **7.8 s**）。

```csharp
using LightExcel.DataExchange;

// 1. 导出当前筛选、排序视图（默认 LightPrint 浅色打印友好 + 保留条件色；数据区默认不合并）
await Sheet.ExportAsync("Orders-View.xlsx", new FileExportOptions { Overwrite = true });

// 1b. 1:1 完整还原深色/浅色当前页面样式
await Sheet.ExportAsync("Orders-1to1.xlsx", new FileExportOptions
{
    Overwrite = true,
    StyleMode = XlsxStyleMode.MatchView
});

// 1c. 百万~千万行极限纯数据导出（跳过样式采样）
await Sheet.ExportAsync("Orders-Raw.xlsx", new FileExportOptions
{
    Overwrite = true,
    StyleMode = XlsxStyleMode.None
});

// 2. 导出当前合并视图（多级表头 + 数据区合并 + ConfigureCellMerges 的计算结果一并写入 Excel）
await Sheet.ExportAsync("Orders-Merged.xlsx", new FileExportOptions
{
    Overwrite = true,
    CellMergeMode = CellMergeExportMode.CurrentView
});

// 3. 导出为 CSV
await Sheet.ExportAsync("Orders.csv", new FileExportOptions { Format = SpreadsheetFileFormat.Csv, Overwrite = true });

// 4. 导出全部源数据（不受当前界面筛选影响）
await SpreadsheetFiles.ExportAsync(OrderColumns, Orders, "Orders-All.xlsx", new FileExportOptions { Overwrite = true });

// 5. 泛型导入 Excel / CSV 到业务集合
await Sheet.ImportAsync<OrderItem>("Orders-View.xlsx", importedList =>
{
    Orders.Clear();
    foreach (var item in importedList) Orders.Add(item);
});
```

---

## 11. 列式纯内存表：自适应零 GC 压缩与 LINQ 风格增删改查（`ColumnarSheetTable`）

当数据量达到 **100 万–1000 万行**（特别是 50–100 列的 ERP / MES 宽表）、希望同时拥有**极限低内存 + 100% 本地全功能交互**时，使用内置高密度列式表 `ColumnarSheetTable` 直接绑定给 `ItemsSource`，自动解锁零装箱渲染、多核并行筛选/排序/查找（200 万行筛选弹窗仅 **2 ms**）、编辑撤销、动态样式与自动/代码合并。

### 一行直读数据库 / 集合 / DataTable（全自动自适应压缩）

内部按列数据分布自动单向升宽、**零精度损失**且在托管堆上 **0 个细胞级对象引用**：
- **文本列**：`byte 1B → ushort 2B → int 4B` 字典；高基数自动切 16 MiB 分块零 GC `Utf8Arena`；
- **`double` 列**：`byte 1B → ushort 2B` 字典 → 无锁原生 `double[]`（IEEE-754 精确去重）；
- **`int` / `long` / `DateTime` 列**：分别自动 `2B→4B`、`2B→4B→8B`（支持 ±922 京）、`4B纯日期→8B DateTime`。

实测真实 **1.42 GB SQLite（200 万行 × 100 列 = 2 亿格）** 全量载入仅占 **~427 MB**（比 POCO 省 ~91%，`DataTable` 约 12 GB OOM）。

```csharp
using LightExcel.Models;

// 方式 A（有实体类，推荐）：返回强类型 ColumnarSheetTable<CorrugatedOrder>（零 POCO 实例化，直接写强类型 LINQ）
using var reader = cmd.ExecuteReader();
var table = ColumnarSheetTable.Load<CorrugatedOrder>(reader, initialCapacity: 2_000_000);
// 已有集合也可以一行转：var table = ColumnarSheetTable.From(ordersList);

// 方式 B（无实体类）：直接按 SQL 原始字段名建表，完全无需实体类
var rawTable = ColumnarSheetTable.Load(reader); // 或 ColumnarSheetTable.From(dataTable)

// 多连接并行读库（可选）：CreateFromReaderSchema<T> + ResizeRows + 多线程 ReadRowFromReader(row, reader)

Sheet.ItemsSource = table; // 直接绑定，全功能通用
```

### 纯 LINQ 风格增删改查与统计（有实体强类型 / 无实体列名双支持，零装箱）

```csharp
// ===== 有实体类（Load<T> / From<T> 返回 ColumnarSheetTable<T>）：全智能提示、零字符串、列号静态固化 =====
table.Set(x => x.BoardThickness, v => v * 1.13);                                    // 整列 O(distinct) < 1 ms
table.Where(x => x.Flute == "BC").Set(x => x.Flute, "特强BC");                      // 单列等值 O(distinct) < 1 ms
table.Where(x => x.Priority == "加急" && x.Layers == 7)
     .Set(x => x.BoxW, v => v + 50)
     .Set(x => x.OrderStatus, "加急处理中");
table.Set("CalcArea", "计算面积", x => x.BoxL * x.BoxW / 1_000_000.0);              // 不存在自动新建计算列
table.AddRow(new CorrugatedOrder { OrderNo = "ORD-NEW-001", Flute = "BC", Layers = 5 });
int    deleted   = table.Where(x => x.OrderStatus == "已完成").Delete();            // 删 144.6 万行 43.2 ms
double sumW      = table.Where(x => x.Priority == "加急").Sum(x => x.BoxW);
int    distinctN = table.DistinctCount(x => x.OrderNo);                             // 零装箱去重计数
string? orderNo  = table.Get(rowIndex, x => x.OrderNo);                             // 强类型读单格

// ===== 无实体类（Load(reader) 返回 ColumnarSheetTable）：直接按列名操作（内置运行时严格类型校验） =====
rawTable.Where(r => r["flute"] == "BC").Set("flute", "特强BC");
rawTable.Set("calc_area", "计算面积", r => r["box_l"] * r["box_w"] / 1_000_000.0);
double sumRaw = rawTable.Where(r => r["priority"] == "加急").Sum(r => r["box_w"]);
int    delRaw = rawTable.Where(r => r["order_status"] == "已完成").Delete();
rawTable.RemoveColumn("calc_area");
// 若误写类型（如 r["box_w"] == "你好"、Set("box_w", "你好")、Sum("flute")），立即抛清晰中文 InvalidOperationException 提示真实类型，绝不静默查出 0 行
```

> 亦保留底层手写建列 + `Span<T>` 直写（`AddInt32Column` / `AddDictionaryStringColumn` / `GetInt32Span`）供极致自定义构建使用。

---

## 12. 千万～亿级超大数据 LRU 按需分页（`PagedSheetDataSource`）与三档选型

### 三档数据接入如何选型？

| 数据规模 | 推荐接入方式 | 本地筛选 / 排序 / 查找 / 合并 / 编辑 / 汇总 | 内存占用 |
| --- | --- | --- | --- |
| **1 ～ 500 万行**<br>（99% 桌面业务） | **`ItemsSource`**（`List<T>` / `ObservableCollection<T>` / `DataTable.DefaultView`） | **全部 100% 原生支持** | 随对象数线性增长 |
| **100 万 ～ 1,000 万行**<br>（宽表 / 又要全功能又要省内存） | **`ColumnarSheetTable`**（仍绑定 `ItemsSource`，支持一行 `Load(reader)` + LINQ 增删改查） | **全部 100% 原生支持**（筛选弹窗 **2 ms**、批量删 144 万行 **43 ms**） | **极省**（200 万 × 100 列 **~427 MB**，1,000 万 × 20 列 `< 1 GiB`） |
| **1,000 万 ～ 1 亿+ 行**<br>（内存装不下 / 远端数据库） | **`ItemsSource = PagedSheetDataSource`**（标准双向链表 LRU 分页） | 筛选 / 排序 / 查找 / 汇总需**下推数据库 SQL**，控件负责恒定内存视口浏览 | **恒定几百 KB ～ 几 MB**（与总行数无关） |

### 适用场景与功能边界（重要）

- **工作原理**：`PagedSheetDataSource` 内部使用标准 **双向链表 + 哈希表 LRU** 常驻页缓存，内存里永远只保留当前屏幕附近最近访问的若干页（如 8 页 × 128 行 = 1,024 行）；滚出热区的冷页自动淘汰，快速拖滚动条时自动取消过期异步读页请求。
- **原生支持**：千万～亿行丝滑滚动、冻结列、列宽调整、列拖动、只读复制、切页卸载/重载自动恢复、`FirstVisibleRow` 双向绑定。
- **明确边界（行业通用限制）**：由于未加载的数千万行不在本机内存中，**本地全表筛选、本地排序、本地 Ctrl+F 查找、本地全表汇总行、本地数据区合并与格内编辑**在分页模式下不可用。业务需要筛选/排序/查找时，请将条件以 `WHERE` / `ORDER BY` 下推至数据库或后端接口，重新创建 `PagedSheetDataSource` 赋给 `ItemsSource` 即可。

### 纯 MVVM 完整接入示例（零 code-behind）

**1. 实现 `ISheetPageProvider`（按页从数据库/接口读取文本）：**

```csharp
using LightExcel.Models;

public sealed class SqlOrderPageProvider : ISheetPageProvider
{
    private readonly string[] _headers = ["订单号", "客户名称", "订单状态", "金额"];
    public int RowCount { get; }          // 例如 SELECT COUNT(*) 得到的 50,000,000
    public int ColumnCount => _headers.Length;
    public string GetColumnHeader(int column) => _headers[column];

    public SqlOrderPageProvider(int totalRows) => RowCount = totalRows;

    public async ValueTask<SheetPage> ReadPageAsync(SheetPageRequest request, CancellationToken ct)
    {
        // 按 request.FirstRow (OFFSET) 和 request.RowCount (FETCH/LIMIT) 查询一页
        var cells = new string[request.RowCount * request.ColumnCount];
        for (int r = 0; r < request.RowCount; r++)
        {
            ct.ThrowIfCancellationRequested();
            int row = request.FirstRow + r;
            int offset = r * request.ColumnCount;
            cells[offset + 0] = $"ORD-{row + 1:D9}";
            cells[offset + 1] = "示例客户";
            cells[offset + 2] = "已完成";
            cells[offset + 3] = "1280.00";
        }
        return new SheetPage(request, cells);
    }
}
```

**2. ViewModel 中创建 `PagedSheetDataSource` 并暴露 `PagedSource` 与 `CurrentFirstRow`：**

```csharp
using LightExcel.Memory;
using LightExcel.Models;

var provider = new SqlOrderPageProvider(totalRows: 10_000_000);
var options = new PagedSheetOptions(
    PageRows: 128,                      // 每页 128 行
    MaximumResidentPages: 8,            // LRU 最多常驻 8 页（超出自动淘汰最久未用页）
    EstimatedByteBudget: 2 * 1024 * 1024);

// 注意：需传入与控件一致的内存预算（默认 EngineMemoryBudget.Shared）
PagedSource = new PagedSheetDataSource(provider, options, EngineMemoryBudget.Shared);

// 随时通过 PagedSource.Statistics 观测常驻页数、累计加载页与 LRU 已淘汰页数：
// var stats = PagedSource.Statistics; // ResidentPages / LoadedPages / DiscardedPages / EstimatedResidentBytes
```

**3. XAML 直接一行绑定（支持切页保活与行号双向滚动）：**

```xml
<sheet:SpreadsheetVisual ItemsSource="{Binding PagedSource}"
                         FirstVisibleRow="{Binding CurrentFirstRow, Mode=TwoWay}"
                         IsReadOnly="True"
                         FrozenColumnCount="1"
                         CanUserCopyPaste="True">
    <sheet:SpreadsheetVisual.Columns>
        <sheet:SheetColumn Header="订单号" Width="150" />
        <sheet:SheetColumn Header="客户名称" Width="140" />
        <sheet:SheetColumn Header="订单状态" Width="100" />
        <sheet:SheetColumn Header="金额" Width="120" />
    </sheet:SpreadsheetVisual.Columns>
</sheet:SpreadsheetVisual>
```

> 销毁页面或替换分页数据源时，请调用旧 `PagedSheetDataSource.Dispose()` 以立即归还共享引擎内存预算。

---

## 13. 实测性能与常见问题 FAQ

### 千万行级实测表现（Intel i7-13650HX / 15.8 GiB RAM，.NET 10 Windows，Release）

| 测试规模 | 关键操作 | 实测表现 | 备注 |
| --- | --- | --- | --- |
| **200 万行 × 100 列真实库**（`ColumnarSheetTable`，2 亿格） | 独立内存 / 筛选弹窗搜索 / 条件删 144.6 万行 / 条件更新 57 万行 / 聚合扫描 | **~427 MB** / **2 ms** / **43.2 ms** / **136.6 ms** / **~49 ms** | **0 GC 对象引用**（比 POCO 省 ~91%） |
| **1000 万行 × 20 列**（`ColumnarSheetTable`） | 绑定+自动合并+首帧 / 随机跳转滚动 / 3 列筛选 / 排序 | **186.8 ms** / **2.34 ms/帧 (427 FPS)** / **71.9 ms** / **182.9–243.5 ms** | 工作集 **917 MiB**（`< 1 GiB`） |
| **1000 万行 POCO**（`List<T>`） | 复合筛选 / 排序 / Ctrl+F 查找 / 表头筛选值 | **353.7 ms** / **612–1,432 ms** / **229–339 ms** / **162–275 ms** | 动态适配当前机器 CPU 核心数 |
| **500 万行实时集合**（`ObservableCollection<T>`） | 格内编辑 / 撤销 / 筛选排序合并态实时增删 | 改 **4.32 ms** · 撤 **0.61 ms** · 增 **92.1 ms** · 删 **136.8 ms** | 全功能实时交互 |
| **1000 万单元格导入导出**（10 万行 × 100 列） | CSV 导出 / XLSX 导出 | **1.54 s** / **1.87 s** | 零 DOM 流式写入 |

### 72 小时（3 天）极限耐力实测报告（6 路高压并发 · 58.70 亿次操作 · 零崩溃零泄漏）

为验证长期驻留工控 / MES / ERP 场景的工业级稳定性，LightExcel（`v3.1.23` 含 `RowStyle`、表级主对齐、`0→N` 锁步与 `Items` 别名）完成了 **连续 72 小时（4,320.09 分钟）、6 个独立高压 WPF 进程并发** 的自动化极限压测，累计 **1,575 万轮、58.70 亿次操作、1,688 万次断言通过、0 崩溃、0 重启、退出后 `EngineReservedBytes = 0`**（另有连续 24 小时 0 异常基线报告随包附带）：

[![72 小时耐力测试最后一小时的百万行滚动实拍](docs/endurance-72h-report/screenshots/soak02_h71.png)](docs/endurance-72h-report/screenshots/soak02_h71.png)

[72 小时详细报告](docs/endurance-72h-report/72h-endurance-report.md) · [HTML 监控台](docs/endurance-72h-report/72h-endurance-dashboard.html) · [原始数据](docs/endurance-72h-report/72h-endurance-report.json)

| 压测进程 | 核心场景 | 72h 总工作量 | 稳态斜率 (`31h→72h`)<br>Priv / Heap / GDI | 72h 性能与稳定性表现 |
| --- | --- | --- | --- | --- |
| **Soak01** | 10 万行合并 + 多按钮 + 滑块模板 + `RowStyle` | 19.1 万轮 / 76.4 万 ops | `+0.027` / `+0.002 MB/h` / `0/h` | Day1→Day3 耗时 `1527 → 1464 ms`（注：第 30h 外部切屏造成 1 次下拉失焦误报，其余 72h 零缺陷） |
| **Soak02** | **100 万行 + `RowStyle` + 居中高速滚动** | 215.3 万轮 / **5,383.5 万次滚动** | `+0.054` / **`-0.004 MB/h`** / `-0.014/h` | **收官仍稳在 `262.0 FPS`**（P95 **`6.89 ms`**，Day3 比 Day1 快 12%） |
| **Soak03** | 4.8 万行增删改 + 排序 + 筛选 + 撤销 | 111.3 万轮 / 556.6 万 ops | **`-0.007`** / `+0.008 MB/h` / `+0.006/h` | UI 延迟均值 `0.49 ms`，结束托管堆仅 **`6.57 MB`** |
| **Soak04** | **高频创建/卸载销毁 + `0→N` 锁步防泄漏** | **78.5 万次完整生灭** | `+0.023` / **`-0.001 MB/h`** / **`0/h`** | 6.8 万次 Gen2 GC 后结束托管堆仅 **`0.83 MB`**，**GDI/USER/Handles 全 0 增长** |
| **Soak05** | **XLSX（含合并）/ CSV 往返导入导出** | 23.1 万轮 / **57.64 亿单元格** | **`-0.064`** / **`0.000 MB/h`** / `-0.014/h` | 结束私有内存 `94.7 MB`（低于基线 10 MB），UI 延迟峰值仅 `9.63 ms` |
| **Soak06** | 4 表同屏并发 + 主题 / DPI 动态切换 | **1,127.7 万轮** / 4,510.7 万 ops | `+0.013` / `+0.001 MB/h` / `-0.014/h` | **收官 `154.5 FPS`**（P95 **`11.74 ms`**），Visual 节点 72h 恒定 `24` |

> 完整交互式离线耐力报告与原始遥测数据已随 NuGet 包一并打包在 `docs/72h-endurance-dashboard.html`、`docs/72h-endurance-report.json` 与 `docs/72h-endurance-report.md` 中（同时保留 24h 基线报告 `docs/24h-endurance-dashboard.html`），解压或直接在浏览器打开即可查阅全 3 天曲线。

### 常见问题（FAQ）

1. **Q：装完控件后为什么双击不能编辑、点表头不能排序/筛选？**\
   A：出于业务安全，这些交互默认关闭。在 XAML 上加 `IsReadOnly="False" CanUserSortColumns="True" CanUserFilterColumns="True" CanUserCopyPaste="True"` 即可。
2. **Q：怎么让表格加载完数据默认选中第一行？**\
   A：给控件设 `SelectedIndex="0"`（或绑定初始值为 `0` 的 ViewModel 属性）。
3. **Q：在 TabControl / 导航页之间切换页面，滚动位置、排序和合并会丢吗？**\
   A：不会。页面 `Unloaded` 时引擎自动释放渲染和查询缓存（`0 B` 内存残留），重新切回 `Loaded` 时自动无闪屏恢复滚动位置、当前排序、自动合并、手动合并与 `ConfigureCellMerges` 规则。
4. **Q：多核并行功能在 4 核、8 核、16 核电脑上都能跑吗？**\
   A：全部并行算法均动态读取 `Environment.ProcessorCount` 与线程池调度，没有写死核心数，任意核数电脑都能自动自适应。
5. **Q：为什么带 `Sum` / `Compute` 计算结果的合并单元格不能直接编辑？**\
   A：因为该格显示的是多行汇总结果，直接覆盖会误伤原始明细。请先取消合并，或修改对应明细字段，合并格会自动实时重算。

---

## 14. 演示项目、问题反馈与授权

- **官方完整开源演示项目**：[https://github.com/hu-xiao-tian/LightExcel.StandardWpf](https://github.com/hu-xiao-tian/LightExcel.StandardWpf)（含三级表头、100 列宽表、千万行 LRU 分页、星号列宽、格内控件、合并求和与导入导出完整源码。运行前请按页首说明准备示例数据库。）
- **问题反馈 / 技术支持邮箱**：`2285161881@qq.com`（也可通过 NuGet 页面 **Contact owners** 联系）
- **授权说明**：**个人非商业使用免费，商业使用须事先取得书面授权。** 商业产品、有偿服务和企业内部业务系统属于商业使用。完整条款见包内 `LICENSE.txt` / NuGet **License Info**。

Personal non-commercial use is free of charge. Commercial use requires prior written authorization. Contact: `2285161881@qq.com`.
