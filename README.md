# LightExcel 3.2.6 开发与使用手册

**LightExcel** 是面向工业软件、MES/ERP、报表与大数据桌面端的高性能 WPF 电子表格控件，基于原生 `DrawingVisual` 虚拟化渲染内核打造，支持 **`.NET 8 / 9 / 10+` 与 `.NET Framework 4.8` 双框架**，提供贴近 WPF `DataGrid` 的开发体验，同时具备百万～千万级流畅滚动、零装箱列式存储、多级表头、强类型公式合并、增量写回数据库与 1:1 Excel 导入导出能力。

`LightExcel.StandardWpf` 是两个 LightExcel NuGet 包的 WPF 演示项目，需要 Windows x64 和 .NET 10 SDK。

1. 打开 `LightExcel.StandardWpf.slnx` 并生成项目。
2. 下载并解压基础数据库，将 `corrugated.db` 放入程序同级的 `data` 文件夹。[下载基础数据库](https://github.com/hu-xiao-tian/LightExcel.StandardWpf/releases/download/test-data-corrugated-2m/corrugated.zip)
3. 如需 200 万行演示，将 `corrugated-2m.db` 解压到同一文件夹。[下载压测数据库](https://github.com/hu-xiao-tian/LightExcel.StandardWpf/releases/download/test-data-corrugated-2m/corrugated-2m.zip)
4. 启动 `LightExcel.StandardWpf.exe`。

- **技术联系**：`2285161881@qq.com`

---

## 目录

- [核心设计架构：三层正交分工](#核心设计架构三层正交分工)
- [第 1 章：安装、环境要求与快速上手](#第-1-章安装环境要求与快速上手)
- [第 2 章：数据源接入选型（`ItemsSource` 统一入口）](#第-2-章数据源接入选型itemssource-统一入口)
- [第 3 章：统一列与多级表头系统（`Columns`）](#第-3-章统一列与多级表头系统columns)
- [第 4 章：内置零开销格内控件列与自定义模板](#第-4-章内置零开销格内控件列与自定义模板)
- [第 5 章：统一运行期数据操作中枢（`SheetController`）](#第-5-章统一运行期数据操作中枢sheetcontroller)
- [第 6 章：排序、筛选、查询索引与查找](#第-6-章排序筛选查询索引与查找)
- [第 7 章：格内编辑、剪贴板、拖拽填充与撤销重做](#第-7-章格内编辑剪贴板拖拽填充与撤销重做)
- [第 8 章：WPF 标准数据验证](#第-8-章wpf-标准数据验证)
- [第 9 章：数据区合并引擎（自动 / 手动 / 强类型公式 / 二维矩形）](#第-9-章数据区合并引擎自动--手动--强类型公式--二维矩形)
- [第 10 章：底部实时汇总行](#第-10-章底部实时汇总行)
- [第 11 章：条件样式、选择系统、右键菜单、主题与表格设置](#第-11-章条件样式选择系统右键菜单主题与表格设置)
- [第 12 章：增量变更追踪与写回数据库闭环（增 / 删 / 改全覆盖）](#第-12-章增量变更追踪与写回数据库闭环增--删--改全覆盖)
- [第 13 章：千万级大数据引擎：`ColumnarSheetTable` 与 `PagedSheetDataSource`](#第-13-章千万级大数据引擎columnarsheettable-与-pagedsheetdatasource)
- [第 14 章：Excel (`.xlsx`) 与 CSV 导入导出](#第-14-章excel-xlsx-与-csv-导入导出)
- [第 15 章：多表并发、共享内存预算与 72 小时耐力实测](#第-15-章多表并发共享内存预算与-72-小时耐力实测)
- [第 16 章：`SpreadsheetVisual` 全量 API 速查与常见问题（FAQ）](#第-16-章spreadsheetvisual-全量-api-速查与常见问题faq)

---

## 核心设计架构：三层正交分工

LightExcel 采用清晰的三层职责拆分，既保留标准 WPF `DataGrid` 的开发直觉，又避免 XAML 上堆砌十几个数据操作属性：

| 绑定属性 | 核心职责 | 典型绑定对象 |
| :--- | :--- | :--- |
| **`ItemsSource`** | **只管数据本身**（统一入口，支持运行期无缝切换） | `ObservableCollection<T>`、`List<T>`、`DataTable.DefaultView`、`ColumnarSheetTable<T>`、`ColumnarSheetTable`、`PagedSheetDataSource` |
| **`Columns`** | **只管静态列与表头结构**（单级列、多级分组、列宽、格式、控件列、声明式汇总与自动合并） | XAML `<sheet:SpreadsheetVisual.Columns>` 或 C# `SheetColumnCollection`（不配则按数据源自动生成） |
| **`Controller`** | **统一运行期数据操作中枢**（可选；一处收拢复杂汇总、流式合并、增量变更追踪写库、零控件导入导出） | `SheetController<TRow>`（强类型）或 `SheetController`（无实体列式表/DataTable） |

> 独立属性（`SummaryCalculator`、`CellMergeRules`、`ChangeTracker`、`TrackChanges`）全部完整保留并向后兼容；复杂业务页面推荐直接使用 `Controller` 统一托管，XAML 最简只需 `ItemsSource` + `Columns` + `Controller` 三个核心绑定。

---

## 第 1 章：安装、环境要求与快速上手

### 1.1 运行环境与 NuGet 包

- **支持框架**：`.NET 8.0 / 9.0 / 10.0+ (net8.0-windows)` 与 `.NET Framework 4.8 (net48)`，支持 `AnyCPU` / `x64` / `x86`。
- **包说明**：
  - **`LightExcel.Core`（必装）**：核心渲染控件、数据绑定、编辑、验证、汇总、合并、列式内存表、分页引擎、变更追踪与 `SheetController`。
  - **`LightExcel.DataExchange`（按需安装）**：Excel (`.xlsx`) 与 CSV 导入导出（支持样式还原、合并单元格、冻结窗格、进度条 DataBar、下拉校验与图片嵌图）。

```xml
<ItemGroup>
  <PackageReference Include="LightExcel.Core" Version="3.2.6" />
  <!-- 需要 Excel / CSV 导入导出时再引用 -->
  <PackageReference Include="LightExcel.DataExchange" Version="3.2.6" />
</ItemGroup>
```

### 1.2 3 分钟跑通第一个表格（标准 MVVM）

**1）定义数据模型（实现 `INotifyPropertyChanged` 可支持实时属性变更同步）：**

```csharp
public class OrderItem
{
    public string OrderNo { get; set; } = "";
    public string Customer { get; set; } = "";
    public DateTime OrderDate { get; set; }
    public int Quantity { get; set; }
    public decimal Amount { get; set; }
}
```

**2）准备 ViewModel：**

```csharp
using System.Collections.ObjectModel;

public class MainViewModel
{
    public ObservableCollection<OrderItem> Orders { get; } =
    [
        new() { OrderNo = "SO-2026-001", Customer = "景德镇陶瓷", OrderDate = new(2026, 3, 1), Quantity = 500, Amount = 12800.50m },
        new() { OrderNo = "SO-2026-002", Customer = "蓝月亮日化", OrderDate = new(2026, 3, 2), Quantity = 320, Amount = 8640.00m },
    ];
}
```

**3）在 XAML 中声明控件（统一命名空间 `http://schemas.lightexcel.dev/wpf`）：**

```xml
<Window x:Class="Demo.MainWindow"
        xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        xmlns:sheet="http://schemas.lightexcel.dev/wpf"
        Title="LightExcel 快速上手" Width="960" Height="600">
    <sheet:SpreadsheetVisual ItemsSource="{Binding Orders}"
                             IsReadOnly="False"
                             CanUserSortColumns="True"
                             CanUserFilterColumns="True"
                             CanUserCopyPaste="True"
                             ShowRowNumbers="True">
        <sheet:SpreadsheetVisual.Columns>
            <sheet:SheetColumn Header="订单号" BindingPath="OrderNo" Width="130" IsReadOnly="True" IsRowKey="True" />
            <sheet:SheetColumn Header="客户名称" BindingPath="Customer" Width="*" MinWidth="120" />
            <sheet:SheetColumn Header="下单日期" BindingPath="OrderDate" Width="110" StringFormat="{}{0:yyyy-MM-dd}" />
            <sheet:SheetColumn Header="数量" BindingPath="Quantity" Width="90" HorizontalContentAlignment="Right" SummaryType="Sum" />
            <sheet:SheetColumn Header="金额" BindingPath="Amount" Width="120" StringFormat="{}{0:N2}" HorizontalContentAlignment="Right" SummaryType="Sum" />
        </sheet:SpreadsheetVisual.Columns>
    </sheet:SpreadsheetVisual>
</Window>
```

> **提示**：
> - 控件默认启用 `AutoGenerateColumns="True"`，未写 `<Columns>` 时会根据数据源属性自动生成全部列。
> - 需要同时给表格加圆角边框时，直接设置 `CornerRadius="8"`（或外包 `Border`）。

---

## 第 2 章：数据源接入选型（`ItemsSource` 统一入口）

`SpreadsheetVisual.ItemsSource` 是**唯一的数据源属性**，根据业务数据规模选择合适的数据容器，控件内部自动匹配最优读写与渲染路径：

### 2.1 三档数据架构对比

| 档位 | 推荐数据容器 | 适用规模 | 典型内存（100 万行×20 列） | 核心优势 |
| :--- | :--- | :--- | :--- | :--- |
| **标准档** | `ObservableCollection<T>` / `List<T>` / `DataTable.DefaultView` | 1 万 ～ 20 万行 | ~450 – 700 MB | 100% 沿用 WPF 习惯、支持逐条 `Add/Remove/Replace` 实时推送与 `INotifyDataErrorInfo` |
| **列式高性能档** | `ColumnarSheetTable<T>`（强类型）<br>`ColumnarSheetTable`（无实体） | 10 万 ～ 500 万行 | **~48 – 95 MB**<br>（GC 托管引用接近 **0**） | 一行代码直读 `IDataReader`、省内存 10×～15×、词典/定点数/UTF-8 Arena 全自动零损压缩、多核毫秒级排序筛选、LINQ 风格读写 |
| **超大分页档** | `PagedSheetDataSource` | 500 万 ～ 亿级行 | **~15 – 40 MB 恒定** | LRU 按需拉页，不把全表装入内存，适合只读浏览/流水查询 |

### 2.2 动态切换与实时刷新

```csharp
// 1. 绑定 ObservableCollection<T>（Add / Remove / Replace 自动同步，不整表重建）
Sheet.ItemsSource = orders;

// 2. 绑定 DataTable（推荐绑定 DefaultView 或直接绑定 DataTable）
Sheet.ItemsSource = dataTable.DefaultView;

// 3. 运行期无缝切换数据源类型（PagedSheetDataSource <-> List<T> <-> ColumnarSheetTable <-> null）
Sheet.ItemsSource = columnarTable;

// 4. 外部静默修改了普通 List<T> 或对象未实现 INotifyPropertyChanged 时，手动刷新当前视图
Sheet.Items.Refresh();
```

### 2.3 读取当前视图（`Items`）与跨线程安全快照

- **`Sheet.Items`**：与 WPF `DataGrid.Items` 语义一致的只读实时集合，按当前**筛选与排序后的显示顺序**返回数据行；支持 XAML 单向回写绑定（`Items="{Binding ViewItems, Mode=OneWayToSource}"`）。
- **跨线程统计/导出快照**：切勿直接把 `Sheet.Items` 扔进 `Task.Run` 遍历，应在 UI 线程快速拷贝或使用 `ReadViewAsync<T>`：

```csharp
// 方式 1：UI 线程拷贝快照
var snapshot = Sheet.Items.Cast<OrderItem>().ToList();

// 方式 2：安全异步逐行遍历当前视图
await Sheet.ReadViewAsync<OrderItem>(item =>
{
    // 顺序访问当前筛选/排序后的每一行
});
```

---

## 第 3 章：统一列与多级表头系统（`Columns`）

LightExcel 将**单级列**与**多级分组表头**统一收口到同一个 `Columns` 属性（类型 `SheetColumnCollection`），彻底杜绝两套属性冲突。

### 3.1 单级列：XAML 与 C# 写法

**XAML 写法**（同时支持 `BindingPath="OrderNo"` 与标准 WPF `Binding="{Binding OrderNo, StringFormat={}{0:N2}}"`）：

```xml
<sheet:SpreadsheetVisual.Columns>
    <sheet:SheetColumn Header="订单号" BindingPath="OrderNo" Width="130" IsReadOnly="True" />
    <sheet:SheetColumn Header="金额" Binding="{Binding Amount, StringFormat={}{0:N2}}" Width="120" HorizontalContentAlignment="Right" />
</sheet:SpreadsheetVisual.Columns>
```

**C# 后台写法**（使用 `using (columns.BeginUpdate())` 批量添加数十列仅合并刷新 1 次）：

```csharp
var columns = Sheet.Columns;
using (columns.BeginUpdate())
{
    columns.Clear();
    columns.Add(new SheetColumn { Header = "订单号", BindingPath = nameof(OrderItem.OrderNo), Width = 130, IsReadOnly = true });
    columns.Add(new SheetColumn { Header = "客户名称", BindingPath = nameof(OrderItem.Customer), Width = new DataGridLength(1, DataGridLengthUnitType.Star), MinWidth = 120 });
    columns.Add(new SheetColumn { Header = "下单日期", BindingPath = nameof(OrderItem.OrderDate), Width = 110, StringFormat = "{0:yyyy-MM-dd}" });
    columns.Add(new SheetColumn { Header = "金额", BindingPath = nameof(OrderItem.Amount), Width = 120, StringFormat = "{0:N2}", HorizontalContentAlignment = HorizontalAlignment.Right });
}
```

### 3.2 多级分组表头（三种等价写法，支持任意层级）

**方式 A：XAML 嵌套 `<sheet:SheetColumnGroup>`（层级一目了然，推荐）**

```xml
<sheet:SpreadsheetVisual.Columns>
    <sheet:SheetColumn Header="订单号" BindingPath="OrderNo" Width="130" IsReadOnly="True" />
    <sheet:SheetColumnGroup Header="订单信息">
        <sheet:SheetColumnGroup Header="客户资料">
            <sheet:SheetColumn Header="客户编码" BindingPath="CustCode" Width="100" />
            <sheet:SheetColumn Header="客户名称" BindingPath="CustName" Width="160" />
        </sheet:SheetColumnGroup>
        <sheet:SheetColumnGroup Header="交期与状态">
            <sheet:SheetColumn Header="交货日期" BindingPath="DeliveryDate" Width="110" StringFormat="{}{0:yyyy-MM-dd}" />
            <sheet:SheetColumn Header="状态" BindingPath="OrderStatus" Width="90" />
        </sheet:SheetColumnGroup>
    </sheet:SheetColumnGroup>
</sheet:SpreadsheetVisual.Columns>
```

**方式 B：XAML 平铺路径 `HeaderGroup="一级/二级"`（适合快速给旧单级列加分组）**

```xml
<sheet:SheetColumn Header="客户编码" BindingPath="CustCode" HeaderGroup="订单信息/客户资料" Width="100" />
<sheet:SheetColumn Header="客户名称" BindingPath="CustName" HeaderGroup="订单信息/客户资料" Width="160" />
```

**方式 C：C# / ViewModel 流式 `.AddGroup(...)`（支持绑定 `Columns="{Binding OrderColumns}"`）**

```csharp
var cols = new SheetColumnCollection();
cols.Add(new SheetColumn { Header = "订单号", BindingPath = nameof(Order.OrderNo), Width = 130, IsReadOnly = true, IsRowKey = true });
cols.AddGroup("订单信息", g =>
{
    g.AddGroup("客户资料", sub =>
    {
        sub.Add(new SheetColumn { Header = "客户编码", BindingPath = nameof(Order.CustCode), Width = 100 });
        sub.Add(new SheetColumn { Header = "客户名称", BindingPath = nameof(Order.CustName), Width = 160 });
    });
    g.Add(new SheetColumn { Header = "订单状态", BindingPath = nameof(Order.OrderStatus), Width = 90 });
});
```

### 3.3 列宽自适应、冻结列、行号与显隐

- **列宽模式**：
  - 固定像素：`Width="120"`
  - 自动按内容适配：`Width="Auto"`
  - 星号比例分配：`Width="*"`、`Width="2*"`（配合 `MinWidth` / `MaxWidth` 约束，视口缩小时不挤死、放大时自动铺满，无多余空白）
- **冻结列**：`FrozenColumnCount="2"` 锁定左侧前 2 列不随横向滚动移动。
- **自动行号**：`ShowRowNumbers="True"`（默认 `True`）在左侧显示 1 起始行号；设为 `False` 可隐藏行号列。
- **隐藏列**：设置 `column.Visibility = Visibility.Collapsed` 即可动态隐藏，分组表头会自动重新计算跨度。

### 3.4 `SheetColumn` 全量属性速查

| 属性 | 类型 | 默认值 | 说明 |
| :--- | :--- | :--- | :--- |
| `Header` | `string` | `""` | 列标题文本 |
| `HeaderGroup` | `string?` | `null` | 平铺多级表头路径，以 `/` 分隔（如 `"订单信息/客户资料"`） |
| `BindingPath` / `Binding` | `string` / `BindingBase?` | `""` / `null` | 绑定字段名或 WPF `Binding`（支持 `Converter`、`StringFormat`） |
| `StringFormat` | `string?` | `null` | 显示格式字符串（如 `"{0:yyyy-MM-dd}"`、`"{0:N2}"`） |
| `ColumnKey` | `string?` | `null` | 稳定列标识（列标题或字段重名时用于布局记忆与列样式定位） |
| `IsRowKey` | `bool` | `false` | 标记该列为业务行主键（免配整表 `MergeKeyPath`，供固定合并与导入追踪使用） |
| `Width` / `MinWidth` / `MaxWidth` | `DataGridLength` / `double` | `Auto`/默认 | 支持像素、`Auto`、`*`/`2*` 及最小/最大宽度限制 |
| `Visibility` | `Visibility` | `Visible` | 控制该列显示或折叠隐藏 |
| `DisplayIndex` | `int` | `-1` | 显示列序号 |
| `IsReadOnly` | `bool` | `false` | 该列是否禁止编辑、粘贴与拖拽填充 |
| `CanUserSort` / `SortMemberPath` / `SortDirection` | `bool` / `string?` / `ListSortDirection?` | `true` / `null` / `null` | 控制列排序开关、实际排序字段与排序方向 |
| `CanUserFilter` / `CanUserReorder` / `CanUserResize` / `CanUserHide` | `bool` | `true` | 单列维度的筛选、拖列、调宽与隐藏权限 |
| `HorizontalContentAlignment` / `VerticalContentAlignment` | `HorizontalAlignment?` / `VerticalAlignment?` | `null` | 单列数据单元格对齐（`null` 沿用整表默认） |
| `HeaderHorizontalContentAlignment` / `HeaderVerticalContentAlignment` | `HorizontalAlignment?` / `VerticalAlignment?` | `null` | 单列表头对齐 |
| `SummaryType` / `SummaryFormat` / `SummaryText` | `SheetSummaryType` / `string?` | `None` / `null` | 声明式底部汇总类型（`Count`/`Sum`/`Average`/`Min`/`Max`/`CountDistinct`）、格式与静态文案 |
| `MergePolicy` / `MergeParentPath` / `MergeComparison` | 枚举 / `string?` | `None` / `null` / `Ordinal` | 自动合并策略（`None`/`SameValue`/`WithinParentGroup`）、上级分组字段与比较方式 |
| `CellStyle` / `ElementStyle` / `HeaderStyle` | `Style?` | `null` | 单列 WPF 样式覆写 |

---

## 第 4 章：内置零开销格内控件列与自定义模板

LightExcel 内置 **8 种原生 `DrawingVisual` 零控件自绘列**（百万行不创建任何 WPF 子控件，滚动帧率与纯文本几乎一致）以及 **1 种视口虚拟化自定义模板列**：

### 4.1 9 类标准列一览

| 列类型 | 渲染机制 | 核心特性 |
| :--- | :--- | :--- |
| `SheetTextColumn` | `DrawingVisual` | 标准文本列，等价于 `SheetColumn` |
| `SheetCheckBoxColumn` | `DrawingVisual` | 矢量勾选框，支持 `IsThreeState="True"`、单击即切、支持高亮色 `AccentColor` |
| `SheetToggleSwitchColumn` | `DrawingVisual` | 现代胶囊开关，支持 `OnText="启用"` / `OffText="停用"` 与 `AccentColor` |
| `SheetComboBoxColumn` | 按需弹层 | 静态列表 `ItemsSource` 或行级联动下拉 `ItemsSelector`（仅点击时弹出浮层） |
| `SheetDatePickerColumn` | 按需弹层 | 日期选择列，点击弹出日历浮层，支持 `StringFormat` |
| `SheetProgressBarColumn` | `DrawingVisual` | 矢量圆角进度条，支持 `Minimum`/`Maximum`/`ShowText`/`TextFormat`/`AccentColor` |
| `SheetButtonColumn` | `DrawingVisual` | 单按钮快捷写法或嵌套多个 `<sheet:SheetCellButton>`，支持 `Primary`/`Success`/`Warning`/`Danger`/`Outline`/`Link` 7 种风格与 `Command` 绑定 |
| `SheetImageColumn` | `DrawingVisual` | 异步解码+缓存缩略图，支持 `ImageSource`、`Uri`、本地路径与 `byte[]`，支持 `Stretch`、`CornerRadius`、`ImageWidth`/`ImageHeight` |
| `SheetTemplateColumn` | 视口容器池 | 标准 WPF `<DataTemplate>`（仅创建可见行数量的容器，滚动自动复用，零泄漏） |

### 4.2 格内控件列完整 XAML 案例

```xml
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}"
                         IsReadOnly="False"
                         CellButtonClicked="OnCellButtonClicked">
    <sheet:SpreadsheetVisual.Columns>
        <sheet:SheetTextColumn Header="订单号" Binding="{Binding OrderNo}" Width="120" IsReadOnly="True" />
        <sheet:SheetCheckBoxColumn Header="已审核" Binding="{Binding IsApproved}" IsThreeState="False" AccentColor="#38BDF8" Width="72" />
        <sheet:SheetToggleSwitchColumn Header="加急" Binding="{Binding IsUrgent}" OnText="开" OffText="关" AccentColor="#22C55E" Width="84" />
        <sheet:SheetComboBoxColumn Header="状态" Binding="{Binding Status}" ItemsSource="{Binding DataContext.StatusOptions, RelativeSource={RelativeSource AncestorType=UserControl}}" Width="100" />
        <sheet:SheetDatePickerColumn Header="交期" Binding="{Binding DeliveryDate}" StringFormat="{}{0:yyyy-MM-dd}" Width="115" />
        <sheet:SheetProgressBarColumn Header="完工率" Binding="{Binding Progress}" Minimum="0" Maximum="100" TextFormat="{}{0:0}%" AccentColor="#3B82F6" Width="120" />
        <sheet:SheetImageColumn Header="样图" Binding="{Binding ThumbnailPath}" ImageWidth="24" ImageHeight="24" CornerRadius="4" Width="64" />

        <!-- 单按钮极简写法（直接绑定 VM 命令，CommandParameter 默认传当前行对象） -->
        <sheet:SheetButtonColumn Header="详情" Content="查看" ButtonStyle="Primary"
                                 Command="{Binding DataContext.OpenDetailCommand, RelativeSource={RelativeSource AncestorType=UserControl}}"
                                 Width="78" />

        <!-- 多按钮并排写法（支持按行动态隐藏/禁用） -->
        <sheet:SheetButtonColumn Header="操作" Width="136">
            <sheet:SheetCellButton Key="edit" Text="编辑" ButtonStyle="Outline"
                                   Command="{Binding DataContext.EditCommand, RelativeSource={RelativeSource AncestorType=UserControl}}" />
            <sheet:SheetCellButton Key="del" Text="删除" ButtonStyle="Danger"
                                   Command="{Binding DataContext.DeleteCommand, RelativeSource={RelativeSource AncestorType=UserControl}}" />
        </sheet:SheetButtonColumn>

        <!-- 自定义 DataTemplate（仅对可见行创建容器，自动复用） -->
        <sheet:SheetTemplateColumn Header="自定义标签" Width="110">
            <sheet:SheetTemplateColumn.CellTemplate>
                <DataTemplate>
                    <Border Background="#2238BDF8" CornerRadius="4" Padding="6,2" VerticalAlignment="Center">
                        <TextBlock Text="{Binding Priority}" Foreground="#38BDF8" HorizontalAlignment="Center" />
                    </Border>
                </DataTemplate>
            </sheet:SheetTemplateColumn.CellTemplate>
        </sheet:SheetTemplateColumn>
    </sheet:SpreadsheetVisual.Columns>
</sheet:SpreadsheetVisual>
```

> **代码事件回调**：如果不绑 `Command`，也可以直接监听 `CellButtonClicked`，从 `e.ButtonKey`、`e.RowItem`、`e.RowIndex` 获取点击的按钮与数据行。

---

## 第 5 章：统一运行期数据操作中枢（`SheetController`）

当页面同时需要**复杂汇总 + 动态合并 + 增量写库 + Excel 导入导出**时，使用 **`SheetController<TRow>`**（强类型）或 **`SheetController`**（无实体列式表 / DataTable），可让 ViewModel **零接触 UI 控件**（彻底告别 `CommandParameter="{Binding ElementName=Sheet}"`）。

### 5.1 ViewModel 写法（一处收拢四项能力）

```csharp
using LightExcel.Controls;
using LightExcel.DataExchange;

public class OrdersViewModel
{
    public ObservableCollection<OrderItem> SourceOrders { get; set; } = [];
    public SheetColumnCollection OrderColumns { get; } = BuildColumns();

    // 一个中枢对象同时管：汇总 + 合并 + 变更追踪 + 导入导出
    public SheetController<OrderItem> SheetOps { get; }

    public OrdersViewModel()
    {
        SheetOps = new SheetController<OrderItem>
        {
            TrackChanges = true,          // 自动追踪增删改，用于增量写回数据库
            ShowUnsavedIndicators = true  // 未保存格左上角显示轻微蓝色角标
        }
        .SetSummary((view, ct) => new
        {
            OrderNo = $"共 {view.RowCount:N0} 单",
            Quantity = view.SumInt64(nameof(OrderItem.Quantity), ct),
            Amount = view.SumDecimal(nameof(OrderItem.Amount), ct)
        });
    }

    // 1. 动态应用强类型流式合并
    public void ApplyMerge() => SheetOps.Merge(m => m
        .WhenSame(o => o.Customer, g => g
            .Merge(o => o.Customer)
            .Merge(o => o.Amount).Sum(format: "小计 #,##0.00")));

    public void ClearMerge() => SheetOps.ClearMerges();

    // 2. 纯 MVVM 零控件导出（无需传入 SpreadsheetVisual）
    public Task ExportCurrentViewAsync() => SheetOps.ExportViewAsync(new FileExportOptions
    {
        StyleMode = XlsxStyleMode.LightPrint,
        CellMergeMode = CellMergeExportMode.CurrentView
    });

    public Task ExportAllSourceAsync() => SheetOps.ExportSourceAsync();

    public Task ImportExcelAsync() => SheetOps.ImportAsync(rows => SourceOrders = rows);

    // 3. 保存增量修改到数据库并清脏
    public async Task SaveToDatabaseAsync()
    {
        if (!SheetOps.HasChanges) return;
        var diff = SheetOps.GetChanges(); // 强类型 SheetChangeSet<OrderItem>
        await _repository.SaveChangesAsync(diff);
        SheetOps.AcceptChanges();
    }

    public void DiscardChanges() => SheetOps.RejectChanges();
}
```

### 5.2 对应 XAML（清爽极简）

```xml
<sheet:SpreadsheetVisual ItemsSource="{Binding SourceOrders}"
                         Columns="{Binding OrderColumns}"
                         Controller="{Binding SheetOps}"
                         IsReadOnly="False" />
```

> **提示**：
> - `SheetController` 实现了 `INotifyPropertyChanged`，按钮可直接绑定 `IsEnabled="{Binding SheetOps.HasChanges}"`，状态栏可直接绑定 `Text="{Binding SheetOps.ChangedRowCount}"`。
> - 对于无实体 `ColumnarSheetTable`（不写 `Columns`），使用非泛型 `new SheetController { TrackChanges = true }` 即可完全同等运作。
> - 如果在 XAML 中同时显式设置了独立属性（如 `SummaryCalculator`、`CellMergeRules`、`ChangeTracker`），独立属性依然有效，不会冲突。

---

## 第 6 章：排序、筛选、查询索引与查找

### 6.1 排序（表头交互 & 代码调用）

- 开启 `CanUserSortColumns="True"`（默认 `True`）后，左键点击列头依次在 **升序 → 降序 → 还原** 间切换；按住 **`Shift` + 点击** 可多列组合排序。
- 代码排序：

```csharp
// 第 4 列降序
Sheet.SortColumn(4, ListSortDirection.Descending);
// 追加第 0 列升序作为次排序键
Sheet.SortColumn(0, ListSortDirection.Ascending, append: true);
// 清除第 4 列排序
Sheet.SortColumn(4, null);
```

### 6.2 筛选（表头 Excel 风格菜单 & 代码表达式 `SheetFilter`）

- 开启 `CanUserFilterColumns="True"`（默认 `True`）后，右键点击列头或点击筛选图标打开多选值/范围/关键词筛选菜单。
- 代码表达式筛选（异步不阻塞 UI，不修改外部原始集合）：

```csharp
using LightExcel.Queries;

// 组合筛选：客户包含 "陶瓷" 且 金额 >= 5000
var filter = SheetFilter.And(
    SheetFilter.Contains(nameof(OrderItem.Customer), "陶瓷"),
    SheetFilter.GreaterThanOrEqual(nameof(OrderItem.Amount), 5000m));

await Sheet.ApplyFilterAsync(filter);

// 清除全部筛选
await Sheet.ClearFilterAsync();

// 外部静默改了集合元素属性后，按当前筛选条件重新评估
await Sheet.RefreshFilterAsync();
```

### 6.3 查询索引开关（`IsFilterIndexEnabled`）

- 默认 `IsFilterIndexEnabled="False"`（极省内存，普通扫描在 10 万行内已在毫秒级）。
- 对 50 万～数百万行高频做等值/区间筛选时，开启 `IsFilterIndexEnabled="True"` 可在后台懒建索引，将重复筛选提速数倍至数十倍；`FilterError` 可观测筛选异常。

### 6.4 表格内查找（`Ctrl+F`）

- 默认 `CanUserFind="True"`，按 `Ctrl+F` 弹出悬浮查找栏（支持指定列、大小写区分、回车跳下一条、`Shift+Enter` 跳上一条、`Esc` 关闭）。
- 代码调用：`Sheet.OpenFind()`、`Sheet.CloseFind()`、`await Sheet.FindAsync("SO-001", columnIndex: 0, matchCase: false)`。

---

## 第 7 章：格内编辑、剪贴板、拖拽填充与撤销重做

### 7.1 编辑与只读控制

- 默认 `IsReadOnly="True"`（防误改，只读态选中整行，支持 `Ctrl+C` 复制）。
- 设为 `IsReadOnly="False"` 开启格内编辑：双击单元格、按 `F2` 或直接键入字符进入编辑，`Enter`/`Tab` 提交，`Esc` 取消。
- 只读列设置 `SheetColumn.IsReadOnly="True"` 后，该列会同时拦截双击编辑、粘贴覆盖与拖拽填充。
- 常用编辑事件与代码写入：
  - `BeginningEdit`：进入编辑前可置 `e.Cancel = true` 动态按行禁编（例如“已审核订单不可编辑”）。
  - `PreparingCellForEdit` / `CellEditEnding` / `EditFailed`。
  - 代码写入（自动经过类型转换、只读检查与数据验证）：

```csharp
if (!Sheet.TrySetCellValue(row: 0, column: 4, value: "12800.50", out string? error))
{
    MessageBox.Show($"写入失败：{error}");
}
```

### 7.2 剪贴板复制粘贴与拖拽填充

- **`CanUserCopyPaste`**：设为 `True` 启用 `Ctrl+C` / `Ctrl+V`（与 Excel 制表符格式 100% 互通，支持多行多列区域粘贴，遇只读列自动拒绝整块保护数据一致）。代码接口：`await Sheet.CopyAsync()`、`await Sheet.PasteAsync()`、`await Sheet.PasteAsync("100\t200")`。
- **拖拽填充柄**：非只读模式下，拖动选区右下角填充柄可向下/向右自动填充；若目标包含只读列，系统会智能跳过只读列并弹出轻提示，`FillSkippedCellCount` 记录跳过格数。

### 7.3 多步撤销与重做

- 默认 `IsUndoEnabled="True"`、`UndoLimit="100"`；支持编辑、粘贴、填充、Delete 清空、格内控件切换以及固定合并的 `Ctrl+Z` / `Ctrl+Y` 多步回退。
- 代码接口：`await Sheet.UndoAsync()`、`await Sheet.RedoAsync()`、`Sheet.ClearUndo()`，状态属性 `CanUndo`/`CanRedo`/`UndoCount`/`RedoCount`。

### 7.4 鼠标与键盘快捷键速查

| 操作 | 功能说明 |
| :--- | :--- |
| 方向键 / `Tab` / `Shift+Tab` / `Enter` | 切换活动单元格或行 |
| `PageUp` / `PageDown` / `Home` / `End` / `Ctrl+Home` / `Ctrl+End` | 翻页、跳转首尾列或全表首尾 |
| 鼠标滚轮 | 单选态上下切换选中行并保持可见（`WheelMovesSelection="True"`）；多选态或按住 `Ctrl` 自动仅滚动视口不破坏多选 |
| `Shift + 鼠标滚轮` | 宽表横向平滑滚动 |
| `Ctrl + 单击` / `Shift + 单击` / `Ctrl + A` | 跳选多行、连选区域、全选（需 `SelectionMode="Extended"`） |
| `F2` / 双击 / `Esc` | 进入编辑 / 取消编辑 |
| `Ctrl+C` / `Ctrl+V` / `Delete` | 复制 / 粘贴 / 清空可写单元格 |
| `Ctrl+Z` / `Ctrl+Y` | 撤销 / 重做 |
| `Ctrl+F` | 打开表内查找条 |

---

## 第 8 章：WPF 标准数据验证

默认 `IsDataValidationEnabled="True"`，无缝支持 WPF 全套数据验证协议，并原生以红框、右上角红三角及悬停 `ToolTip` 展示错误（零子控件开销）：

### 8.1 支持的 5 种验证路径

| 验证方式 | 拦截级别 | 适用场景 |
| :--- | :--- | :--- |
| **`CellValidating` 事件** | **硬拦截**（阻止写入模型） | 写入前业务规则校验（如单价不能为负、折扣范围 0~1），兼容对象集合与 `ColumnarSheetTable` |
| **`INotifyDataErrorInfo`** | 软提示（写入后实时高亮错误） | 现代 MVVM 模型异步/跨字段校验（如 `CommunityToolkit.Mvvm` 的 `ObservableValidator`） |
| **`IDataErrorInfo`** | 软提示 | 传统 WPF 模型校验 |
| **`DataRow.SetColumnError`** | 软提示 | `DataTable` / `DataView` 原生列错误 |
| **手动 `SetCellError` / `ClearCellErrors`** | 软提示 | 服务端接口批量返回错误后直接标红指定行列（兼容 `ColumnarSheetTable`） |

### 8.2 完整示例（硬拦截 + 外部回标）

```csharp
// 1. 写入前硬拦截
Sheet.CellValidating += (_, e) =>
{
    if (e.BindingPath == nameof(OrderItem.Quantity) &&
        e.NewValue is int qty && qty <= 0)
    {
        e.ErrorMessage = "数量必须大于 0";
        e.Cancel = true; // 阻止写入，单元格保留原值
    }
};

// 2. 服务端提交校验失败后手动标红单元格
Sheet.SetCellError(row: 2, column: 4, "金额超出客户授信额度");

// 3. 查询与清除错误
if (Sheet.HasValidationErrors)
{
    IReadOnlyList<string> errors = Sheet.GetCellErrors(2, 4);
}
Sheet.ClearCellErrors();
```

- 可通过 `ValidationIndicatorStyle` 自定义错误边框/角标颜色；通过 `ValidationErrorsChanged` 监听错误状态变化；设为 `IsDataValidationEnabled="False"` 可零开销关闭全部验证。

---

## 第 9 章：数据区合并引擎（自动 / 手动 / 强类型公式 / 二维矩形）

LightExcel 的数据区合并引擎遵循**“只改变视觉显示与合并导出，绝不破坏底层原始明细数据”**原则——合并后排序、筛选、计算、导出平铺明细或写回数据库，每一行底层对象依然保持原值。

### 9.0 选型指南：4 种合并方式怎么选？

| 合并方式 | 核心属性 / 入口 | 适用场景 | 性能与特点 |
| :--- | :--- | :--- | :--- |
| **① 自动列合并** | `IsAutoMergeEnabled="True"` + `SheetColumn.MergePolicy` | 按日期、客户、单号等列，相邻同值自动纵向合并（支持父子级联） | 零 C# 代码，百万行秒开即滚，仅在可视窗口实时计算 |
| **② 手动固定合并** | `CanUserMergeCells="True"` + `MergeCellsAsync` / `CellMergesSource` | 用户像 Excel 一样框选右键合并/取消，并按主键持久化保存 | 配合 `IsRowKey="True"`，筛选/排序后精准跟随原行，支持 `Ctrl+Z` 撤销 |
| **③ 流式规则合并（强类型 / 无泛型）** | `Controller.Merge(...)` / `CellMergeRules` / `ConfigureCellMerges` | **业务报表核心**：按组联动合并多列、合并格内显示加减乘除/均值/自定义文案、定点占坑、二维矩形 `Grid`、全自定义动态切分 | 同时支持 `o => o.字段` 智能提示与字符串列名，支持单块独立着色/字号/对齐 |
| **④ 组合叠加** | 上述方式可按优先级共存 | 高优定点占坑块 + 中优规则/手动合并 + 低优自动合并 | 自动避让不重叠，杜绝 Excel 非法的 L 形 / 梯形交叉合并 |

---

### 9.1 自动合并指定列（零代码，百万行秒开）

只需两步：① 表格开启 `IsAutoMergeEnabled="True"`；② 在需要合并的列上设置 `MergePolicy`：

- `SheetMergePolicy.None`（默认）：不自动合并。
- `SheetMergePolicy.SameValue`：相邻行值相等就纵向合并。
- `SheetMergePolicy.WithinParentGroup`：相邻行值相等，**且上级父列 (`MergeParentPath`) 处于同一合并组内**才合并（防止不同日期的同名客户被跨日期连成一块）。
- `MergeComparison`：可选值比较规则（`Ordinal` 默认、`OrdinalIgnoreCase` 忽略大小写、`CurrentCulture`、`DisplayText` 按格式化后的显示文本比较）。

**完整 XAML 示例（订单日期 → 客户编码 → 客户名称三级级联）：**

```xml
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}"
                         IsAutoMergeEnabled="True">
    <sheet:SpreadsheetVisual.Columns>
        <!-- 第 1 级：相邻同日期自动合并 -->
        <sheet:SheetColumn Header="订单日期" BindingPath="OrderDate"
                           StringFormat="{}{0:yyyy-MM-dd}"
                           MergePolicy="SameValue" Width="110" />

        <!-- 第 2 级：仅在同一“订单日期”分组内，合并相同客户编码 -->
        <sheet:SheetColumn Header="客户编码" BindingPath="CustCode"
                           MergePolicy="WithinParentGroup"
                           MergeParentPath="OrderDate" Width="100" />

        <!-- 第 3 级：仅在同一“客户编码”分组内，合并相同客户名称 -->
        <sheet:SheetColumn Header="客户名称" BindingPath="CustName"
                           MergePolicy="WithinParentGroup"
                           MergeParentPath="CustCode"
                           MergeComparison="OrdinalIgnoreCase" Width="150" />

        <!-- 普通明细列：不合并 -->
        <sheet:SheetColumn Header="产品" BindingPath="Product" Width="120" />
        <sheet:SheetColumn Header="金额" BindingPath="Amount" StringFormat="{}{0:N2}" Width="110" />
    </sheet:SpreadsheetVisual.Columns>
</sheet:SpreadsheetVisual>
```

**C# 后台写法（与 XAML 完全等价）：**

```csharp
Sheet.IsAutoMergeEnabled = true;
Sheet.Columns.Add(new SheetColumn { Header = "订单日期", BindingPath = nameof(Order.OrderDate), MergePolicy = SheetMergePolicy.SameValue, Width = 110 });
Sheet.Columns.Add(new SheetColumn { Header = "客户编码", BindingPath = nameof(Order.CustCode), MergePolicy = SheetMergePolicy.WithinParentGroup, MergeParentPath = nameof(Order.OrderDate), Width = 100 });
```

---

### 9.2 手动固定合并、右键合并与 `IsRowKey` 主键持久化

当需要允许用户像 Excel 一样框选多行多列右键“合并单元格 / 取消合并”，并在重新打开页面或筛选排序后依然保留合并状态时：

**1）XAML 声明：开启 `CanUserMergeCells="True"`，并在主键列打上 `IsRowKey="True"`（免配整表 `MergeKeyPath`）**

```xml
<sheet:SpreadsheetVisual x:Name="Sheet"
                         ItemsSource="{Binding Orders}"
                         CanUserMergeCells="True"
                         CellMergesSource="{Binding SavedMerges}"
                         CellsMerging="OnCellsMerging">
    <sheet:SpreadsheetVisual.Columns>
        <!-- IsRowKey="True" 让合并记录自动绑定到稳定业务主键 OrderNo -->
        <sheet:SheetColumn Header="订单号" BindingPath="OrderNo" IsRowKey="True" Width="130" />
        <sheet:SheetColumn Header="客户名称" BindingPath="CustName" Width="150" />
        <sheet:SheetColumn Header="金额" BindingPath="Amount" Width="110" />
    </sheet:SpreadsheetVisual.Columns>
</sheet:SpreadsheetVisual>
```

**2）代码合并、聚合显示、事件拦截与保存/恢复：**

```csharp
// ① 按坐标合并（第 0~2 行、第 1~2 列：行=0, 列=1, 行跨度=3, 列跨度=2）
Guid id1 = await Sheet.MergeCellsAsync(new SheetMergeRange(row: 0, column: 1, rowCount: 3, columnCount: 2));

// ② 点对点按列名合并，并在合并格显示求和结果（不修改原金额明细）
Guid id2 = await Sheet.MergeCellsAsync(
    startRow: 0, rowCount: 3, columnName: nameof(Order.Amount),
    aggregate: SheetMergeAggregate.Sum, format: "小计 #,##0.00");

// ③ 多列合并 + 自定义计算显示文本
Guid id3 = await Sheet.MergeCellsAsync<Order>(
    startRow: 3, rowCount: 2,
    columnNames: [nameof(Order.CustName), nameof(Order.Amount)],
    formatter: rows => $"{rows[0].CustName}（共 {rows.Count} 单，合计 {rows.Sum(r => r.Amount):N2}）");

// ④ 查询合并状态（Active / Inactive / Missing）与取消合并
SheetCellMergeStatus status = Sheet.GetCellMergeStatus(id1);
await Sheet.UnmergeCellsAsync(id1);
await Sheet.ClearCellMergesAsync(); // 清空全部手动合并

// ⑤ 合并前校验拦截（如禁止跨多列合并）
private void OnCellsMerging(object? sender, SheetCellsMergingEventArgs e)
{
    if (e.Range.ColumnCount > 2)
        e.Cancel = true;
}

// ⑥ 持久化保存与恢复（存入数据库 JSON 后下次直接赋给 CellMergesSource）
IReadOnlyList<SheetCellMergeDefinition> snapshot = await Sheet.CaptureCellMergesAsync();
// 下次加载数据时绑定：
SavedMerges = snapshot;
```

---

### 9.3 流式规则合并：强类型 `o => o.字段`、分组联动与四则运算

流式规则合并支持 **3 种入口**，底层引擎完全一致，按架构风格任选其一：

| 入口方式 | 适用架构 | 应用与清除写法 |
| :--- | :--- | :--- |
| **`SheetController<T>.Merge(...)`**（推荐） | 纯 MVVM（零接触控件） | `SheetOps.Merge(m => ...)` / `SheetOps.ClearMerges()` |
| **`CellMergeRules="{Binding MergeRules}"`** | 纯 MVVM 独立属性 | `MergeRules = SheetCellMergeRules.Create<Order>(m => ...)` / `MergeRules = null` |
| **`Sheet.ConfigureCellMerges<Order>(...)`** | Code-Behind 后台 | `Sheet.ConfigureCellMerges<Order>(m => ...)` / `Sheet.ClearConfiguredCellMerges()` |

> **核心亮点**：所有 `<TRow>` 泛型构建器都提供 **`o => o.字段` 强类型 Lambda 重载**（编译期检查 + 智能提示）以及字符串列名重载；且**只改显示文本与导出结果，绝不修改原始对象字段**。

#### 案例 1：按组联动合并 + 四则运算汇总 + 单列独立着色（最常用）

```csharp
// XAML 只需绑定 Controller="{Binding SheetOps}"（或 CellMergeRules="{Binding MergeRules}"）
SheetOps.Merge(m => m
    // 1. 按“优先级”相邻同值分组
    .WhenSame(o => o.Priority, g => g
        // ① 单列保留原值合并
        .Merge(o => o.Priority)
        // ② 批量让多个列各自独立纵向合并（等价于连续写多个 .Merge）
        .MergeEach(o => o.Plant, o => o.Salesman)
        // ③ 自定义文案统计（rows 为当前合并分组内的完整强类型行列表）
        .Merge(o => o.OrderStatus).Compute(rows => $"同优先级 {rows.Count} 单")
        // ④ 数值四则运算与聚合，并链式覆盖合并块样式
        .Merge(o => o.Amount).Sum(format: "合计 #,##0.00")
            .Foreground("#FACC15").Background("#20FACC15").Bold().FontSize(14)
        .Merge(o => o.UnitPrice).Average(format: "均价 #,##0.00")
        .Merge(o => o.Quantity).Max(format: "最高 #,##0")
        // ⑤ 跨多列合并成 1 个大块（例如把 CustCode 与 CustName 两列合为一个大格显示自定义汇总）
        .MergeBlock(o => o.CustCode, o => o.CustName)
            .Compute(rows => $"{rows[0].CustName}等 {rows.Select(r => r.CustCode).Distinct().Count()} 户"))

    // 2. 同一张表可以继续追加第二组独立分组规则（作用在不冲突的列上）
    .WhenSame(o => o.Layers, g => g
        .Merge(o => o.Layers)
        .Merge(o => o.BoxL).Average(format: "均长 #0"))
);
```

**支持的全部聚合 / 计算方法速查：**

| 方法 | 运算规则 | 示例 |
| :--- | :--- | :--- |
| `.Sum(selector?, format?)` | 连加求和 `v0 + v1 + ... + vn` | `.Sum(format: "合计 #,##0.00")` 或 `.Sum(o => o.Qty * o.Price, "总价 #,##0.00")` |
| `.Subtract(selector?, format?)` | 首值连减后续值 `v0 - v1 - ...` | `.Subtract(format: "差额 0.00")` |
| `.Multiply(selector?, format?)` | 连乘求积 `v0 × v1 × ...` | `.Multiply(format: "积 0.##")` |
| `.Divide(selector?, format?, divideByZeroText?)` | 首值连除后续值（遇 0 显示 `divideByZeroText`） | `.Divide(format: "0.00", divideByZeroText: "—")` |
| `.Average(selector?, format?)` | 算术平均值 | `.Average(format: "均值 0.00")` |
| `.Min(valueColumn?, format?)` / `.Max(...)` | 组内最小值 / 最大值 | `.Min(format: "最低 0.00")` |
| `.Count(format?)` | 组内行数 | `.Count(format: "共 0 条")` |
| `.Text("固定文本")` | 合并块统一显示固定文案 | `.Text("已归档")` |
| `.Compute(rows => ...)` | 任意 C# 自定义公式/拼接文案 | `.Compute(rows => $"{rows.Count}单 / {rows.Sum(r => r.Amount):N0}元")` |

#### 案例 2：自定义相邻合并条件、局部行范围、横向同行相等合并

```csharp
SheetOps.Merge(m => m
    // ① 自定义两行能否合并的业务条件（同一客户且同一天，忽略时分秒）
    .When((prev, curr) => prev.CustCode == curr.CustCode && prev.OrderDate.Date == curr.OrderDate.Date, g => g
        .Merge(o => o.CustName)
        .Merge(o => o.Amount).Sum(format: "日计 #,##0.00"))

    // ② 单列条件过滤：仅对第 0~99 行中“未取消”的订单合并备注列
    .Column(o => o.Remark)
        .RowRange(startRow: 0, rowCount: 100)
        .WhereRow(o => !o.IsCancelled)
        .WhenSame(o => o.Remark)

    // ③ 横向同行合并：同一行内 ColA 与 ColB 值相等时，自动横向合并为 1 格
    .Columns(o => o.PlanMachine, o => o.ActualMachine)
        .WhenColumnsEqual()
        .Text("按计划机台生产")
);
```

#### 案例 3：定点多行×多列合并、按主键列表合并与全动态 `.AddRules(...)`

```csharp
SheetOps.Merge(m => m
    // ① 按显示行坐标定点合并多行×多列（最高优先级占坑，不会被后续规则覆盖）
    .Merge(startRow: 0, rowCount: 3, o => o.CustCode, o => o.CustName)
        .Compute(rows => $"重点客户：{rows[0].CustName}")
        .Background("#1E3A8A").Foreground("#FFFFFF").Bold()

    // ② 按起止列区间定点合并（合并从 ColA 到 ColD 之间的全部连续列）
    .MergeSpan(startRow: 3, rowCount: 2, fromColumn: o => o.BoxL, toColumn: o => o.BoxH)
        .Text("标准尺寸区")

    // ③ 按业务主键列表合并（即使后续筛选或排序，仍按主键绑定行）
    .Key(o => o.OrderNo)
    .MergeKeys(["SO-001", "SO-002"], o => o.Amount)
        .Sum(format: "合单金额 #,##0.00")

    // ④ 全自定义动态算法：遍历全部当前视图行，按任意复杂规则产出合并块（例如“每累计满 1000 ㎡ 切一组”）
    .AddRules((rows, add) =>
    {
        int start = 0;
        decimal acc = 0;
        for (int i = 0; i < rows.Count; i++)
        {
            acc += rows[i].AreaSqm;
            if (acc >= 1000m || i == rows.Count - 1)
            {
                if (i > start)
                    add.Range(start, i - start + 1, o => o.AreaSqm)
                       .Sum(format: "批次面积 #,##0.0㎡")
                       .Foreground("#22C55E").Bold();
                start = i + 1;
                acc = 0;
            }
        }
    })
);
```

---

### 9.4 二维矩形 `Grid` 横纵智能合并与高优避让

传统手动写横竖合并极易产生交叉重叠或 L 形非法区域。使用 `.Grid(...)` 或 `.GridSpan(...)`，引擎会自动在指定多列矩阵内搜索**相邻同值最大矩形**，并严格避让先声明的高优定点块：

```csharp
SheetOps.Merge(m => m
    // 1. 先声明高优定点占坑块
    .Merge(startRow: 0, rowCount: 3, o => o.CustCode, o => o.CustName)
    .Merge(startRow: 4, rowCount: 2, o => o.Product, o => o.BoxType)

    // 2. 左区域二维 Grid：横向优先（优先合成宽矩形，再向下扩展）
    .Grid(o => o.Salesman, o => o.OrderStatus, o => o.Plant, o => o.Priority)
        .Direction(SheetMergeDirection.HorizontalFirst)

    // 3. 右区域二维 Grid：纵向优先 + 按格式化后的显示文本比较 + 仅作用于未归档行
    .GridSpan(fromColumn: o => o.BoxType, toColumn: o => o.Flute)
        .Direction(SheetMergeDirection.VerticalFirst)
        .CompareDisplayText()
        .WhereRow(o => o.OrderStatus != "已归档")
);
```

---

### 9.5 无泛型版本（用于 `DataTable` / 无实体 `ColumnarSheetTable`）

当没有 C# 实体类（直接绑定 `DataTable.DefaultView` 或 `ColumnarSheetTable.Load(reader)`）时，使用非泛型 `SheetController` / `SheetCellMergeRules.Create(...)` / `ConfigureCellMerges(...)`，全部 API 均可直接传字符串列名（支持 `BindingPath`、`ColumnKey` 或列标题）：

```csharp
// 方式 1：通过非泛型 SheetController
var ctrl = new SheetController();
ctrl.Merge(m => m
    .WhenSame("CustCode", g => g
        .Merge("CustCode")
        .Merge("CustName")
        .Merge("Amount").Sum(format: "合计 #,##0.00")
            .Foreground("#38BDF8").Bold())
    .Grid("Plant", "Workshop", "Shift")
        .Direction(SheetMergeDirection.HorizontalFirst));

// 方式 2：独立 MVVM 属性
MergeRules = SheetCellMergeRules.Create(m => m
    .Merge(startRow: 0, rowCount: 2, "CustCode", "CustName")
    .WhenSame("Priority", g => g.Merge("Amount").Average(format: "均 #,##0.00")));
```

---

### 9.6 合并样式定制、运行时查询与 Excel 导出联动

**1）全局合并样式（`MergedCellStyle`）与单规则样式覆写**

- 未单独设置样式的合并块自动使用 `MergedCellStyle`；单条规则调用 `.Foreground(...)` / `.Background(...)` / `.Bold()` / `.FontSize(...)` / `.Align(...)` / `.Style(...)` 时，**仅覆写显式指定的属性**，其余属性继续回退全局 `MergedCellStyle`：

```xml
<!-- XAML 全局默认合并样式 -->
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}" Controller="{Binding SheetOps}">
    <sheet:SpreadsheetVisual.MergedCellStyle>
        <sheet:SheetMergedCellStyle FontSize="13.5"
                                    IsBold="True"
                                    ForegroundColor="#38BDF8"
                                    BackgroundColor="#1838BDF8"
                                    HorizontalContentAlignment="Center"
                                    VerticalContentAlignment="Center" />
    </sheet:SpreadsheetVisual.MergedCellStyle>
</sheet:SpreadsheetVisual>
```

**2）运行时查询与命中测试**

```csharp
// 查询指定行列是否处于合并块内（返回 null 表示普通单元格）
SheetMergeRange? range = Sheet.GetMergedRange(row: 0, column: 4);

// 读取合并块最终显示文本（含 Sum/Average/Compute 计算后的文本）
if (Sheet.TryGetMergedDisplayText(row: 0, column: 4, out string displayText))
{
    Console.WriteLine(displayText); // 例如："合计 350.00"
}

// 鼠标命中测试（自动把点击位置映射到合并块主格与原始行列）
if (Sheet.TryHitTestMergedCell(mousePoint, out SheetCellHitInfo hit) && hit.IsMerged)
{
    // hit.MergeRange / hit.AnchorRow / hit.AnchorColumn
}

// 导出当前视图合并到 Excel（含合并块内的计算文本与样式）
await SheetOps.ExportViewAsync(new FileExportOptions
{
    CellMergeMode = CellMergeExportMode.CurrentView,
    StyleMode = XlsxStyleMode.LightPrint
});
```

---

## 第 10 章：底部实时汇总行

底部汇总行固定停靠在表格可视区域最底部（不随纵向滚动移出视口，横向滚动与上方数据列精确对齐），并在**加载数据、筛选、排序、编辑、增删行、清空数据**时自动触发重算。

### 10.0 选型指南：4 种汇总方式怎么选？

| 方式 | 入口属性 | 适用场景 | 是否写 C# | 百万行性能 |
| :--- | :--- | :--- | :---: | :---: |
| **① 声明式列汇总** | `SheetColumn.SummaryType` / `SummaryText` / `SummaryFormat` | 常规单列计数、求和、均值、最值、去重数 | **零 C# 代码** | 极快（内置零装箱聚合） |
| **② MVVM 零装箱计算器（推荐）** | `Controller.SetSummary(...)` 或 `SummaryCalculator` | 跨列复合公式（良率、均价、废品率）、条件计数、自定义格式文案 | 几行 Lambda | 极快（自动后台线程 + 零装箱直读） |
| **③ Code-Behind 事件** | `SummaryRequested` | 后台代码模式，或需要按数据量动态决定同步/后台计算 | 事件回调 | 极快（支持 `CalculateInBackground`） |
| **④ 手动绑定汇总对象** | `SummaryItem="{Binding ...}"` | 千万级分页模式（`PagedSheetDataSource`）由 SQL `SELECT SUM(...)` 直接算好展示 | 绑定对象 | O(1) 直接显示 |

> **优先级规则**：若同时配置了多种方式，优先级为：`SummaryCalculator` / `Controller.SetSummary` > `SummaryRequested` > 手动 `SummaryItem` > 声明式 `SheetColumn.SummaryType`。

---

### 10.1 方式一：声明式列汇总（零 C# 代码，最简单）

直接在列定义上配置以下 3 个属性，控件**自动显示底部汇总行**并实时维护结果：

- **`SummaryText`**：静态文案（常用于首列写 `"合计"` / `"汇总"`）。
- **`SummaryType`**：支持 6 种内置聚合：
  - `Count`（当前视图总行数）
  - `Sum`（数值求和）
  - `Average`（数值平均）
  - `Min`（最小值，支持数值与日期）
  - `Max`（最大值，支持数值与日期）
  - `CountDistinct`（去重计数，如不重复客户数）
- **`SummaryFormat`**：汇总结果格式字符串（不写时自动沿用该列 `StringFormat`）。

**完整 XAML 示例：**

```xml
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}"
                         CanUserFilterColumns="True"
                         CanUserSortColumns="True">
    <sheet:SpreadsheetVisual.Columns>
        <!-- 首列显示固定文字“合计” -->
        <sheet:SheetColumn Header="订单号" BindingPath="OrderNo" SummaryText="合计" Width="130" />
        <!-- 统计筛选后的不重复客户数 -->
        <sheet:SheetColumn Header="客户名称" BindingPath="CustName"
                           SummaryType="CountDistinct" SummaryFormat="共 {0:N0} 户" Width="150" />
        <!-- 统计单据总条数 -->
        <sheet:SheetColumn Header="产品" BindingPath="Product"
                           SummaryType="Count" SummaryFormat="{}{0:N0} 单" Width="110" />
        <!-- 求总数量 -->
        <sheet:SheetColumn Header="数量" BindingPath="Quantity"
                           SummaryType="Sum" SummaryFormat="{}{0:N0}"
                           HorizontalContentAlignment="Right" Width="95" />
        <!-- 求平均单价 -->
        <sheet:SheetColumn Header="单价" BindingPath="UnitPrice"
                           SummaryType="Average" SummaryFormat="均 {0:N2}"
                           HorizontalContentAlignment="Right" Width="95" />
        <!-- 求总金额 -->
        <sheet:SheetColumn Header="金额" BindingPath="Amount"
                           SummaryType="Sum" SummaryFormat="¥{0:N2}"
                           HorizontalContentAlignment="Right" Width="125" />
        <!-- 最近下单日期 -->
        <sheet:SheetColumn Header="下单日期" BindingPath="OrderDate"
                           StringFormat="{}{0:yyyy-MM-dd}"
                           SummaryType="Max" SummaryFormat="最新 {0:MM/dd}" Width="110" />
    </sheet:SpreadsheetVisual.Columns>
</sheet:SpreadsheetVisual>
```

**C# 后台列定义写法（等价）：**

```csharp
columns.Add(new SheetColumn { Header = "订单号", BindingPath = nameof(Order.OrderNo), SummaryText = "合计", Width = 130 });
columns.Add(new SheetColumn { Header = "金额", BindingPath = nameof(Order.Amount), SummaryType = SheetSummaryType.Sum, SummaryFormat = "¥{0:N2}", HorizontalContentAlignment = HorizontalAlignment.Right, Width = 125 });
```

---

### 10.2 方式二：MVVM 零装箱计算器（跨列公式、百万行首选）

> **核心映射规则（非常关键！）**：
> 汇总回调返回的对象（可以是**匿名对象 `new { ... }`**，也可以是**强类型类如 `OrderSummary`**），其**属性名**会自动按列的 **`BindingPath`** 一一对应显示在对应列底部！例如列绑定 `BindingPath="ScrapPercent"`，返回对象里的 `ScrapPercent = $"{rate:P2}"` 就会精准显示在该列正下方。

#### 案例 A：通过 `SheetController<T>.SetSummary`（最推荐，XAML 零额外属性）

```csharp
// ViewModel
public SheetController<WorkDetail> SheetOps { get; }

public WorkDetailViewModel()
{
    SheetOps = new SheetController<WorkDetail>()
        .SetSummary((view, ct) =>
        {
            if (view.RowCount == 0) return null; // 返回 null 时自动隐藏汇总行

            long finishNum = view.SumInt64(nameof(WorkDetail.FinishNum), ct);
            long scrapNum = view.SumInt64(nameof(WorkDetail.ScrapNum), ct);
            decimal finishSqm = view.SumDecimal(nameof(WorkDetail.FinishSqm), ct);
            decimal scrapSqm = view.SumDecimal(nameof(WorkDetail.ScrapSqm), ct);
            double scrapRate = finishSqm + scrapSqm > 0
                ? (double)(scrapSqm / (finishSqm + scrapSqm)) * 100.0
                : 0;
            int urgentCount = view.CountWhere(nameof(WorkDetail.Priority), "加急", ct);
            DateTime? minDt = view.MinDateTime(nameof(WorkDetail.BeginDt), ct);
            DateTime? maxDt = view.MaxDateTime(nameof(WorkDetail.EndDt), ct);

            // 属性名与各列 BindingPath 一一对应
            return new
            {
                OrderNo = $"共 {view.RowCount:N0} 条（加急 {urgentCount}）",
                BeginDt = minDt?.ToString("MM/dd HH:mm") ?? "",
                EndDt = maxDt?.ToString("MM/dd HH:mm") ?? "",
                FinishNum = finishNum,
                ScrapNum = scrapNum,
                FinishSqm = $"{finishSqm:N2} ㎡",
                ScrapSqm = $"{scrapSqm:N2} ㎡",
                ScrapPercent = $"{scrapRate:0.00}%"
            };
        });
}
```

#### 案例 B：独立属性 `SummaryCalculator`（4 种工厂重载全览）

```xml
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}"
                         Columns="{Binding OrderColumns}"
                         SummaryCalculator="{Binding OrdersSummary}" />
```

```csharp
// ① 标准零装箱同步/后台计算（推荐，同时极速兼容 ObservableCollection<T> 与 ColumnarSheetTable）
OrdersSummary = SheetSummaryCalculator.Create((view, ct) => new
{
    OrderNo = $"共 {view.RowCount:N0} 单",
    Amount = view.SumDecimal(nameof(Order.Amount), ct)
});

// ② 简洁版（不需要 CancellationToken）
OrdersSummary = SheetSummaryCalculator.Create(view => new
{
    OrderNo = $"共 {view.RowCount} 单",
    Quantity = view.SumInt64(nameof(Order.Quantity))
});

// ③ 强类型实体列表版（小中数据量、需要调实体自定义业务方法时非常顺手）
OrdersSummary = SheetSummaryCalculator.Create<Order>((rows, ct) =>
{
    decimal netProfit = 0m;
    foreach (var r in rows)
    {
        ct.ThrowIfCancellationRequested();
        netProfit += r.CalcNetProfit(); // 直接调用实体上的复杂业务方法
    }
    return new { OrderNo = $"共 {rows.Count} 单", Amount = $"净利 ¥{netProfit:N2}" };
});

// ④ 异步版（如需要结合汇率/配置异步查表）
OrdersSummary = SheetSummaryCalculator.CreateAsync(async (view, ct) =>
{
    decimal totalCny = view.SumDecimal(nameof(Order.Amount), ct);
    decimal rate = await _fxService.GetUsdRateAsync(ct);
    return new { OrderNo = $"共 {view.RowCount:N0} 单", Amount = $"${totalCny / rate:N2}" };
});
```

#### 案例 C：无实体 `ColumnarSheetTable` / `DataTable` 汇总

```csharp
// 无需实体类，直接传 SQL 列名即可走零装箱直通聚合
var ctrl = new SheetController()
    .SetSummary((view, ct) => new
    {
        order_no = $"共 {view.RowCount:N0} 行",
        cust_code = $"{view.CountDistinct("cust_code", ct):N0} 户",
        amount = view.SumDecimal("amount", ct)
    });
```

#### `SheetViewContext` 全量内置聚合与遍历 API 速查

| 成员 | 返回类型 | 说明 |
| :--- | :--- | :--- |
| `RowCount` | `int` | 当前视图有效行数（已过滤） |
| `IsColumnar` | `bool` | 当前数据源是否为列式表 `ColumnarSheetTable` |
| `SumInt64(field, ct)` | `long` | 整数列零装箱求和（`int`/`long`/`short`/`byte`） |
| `SumDecimal(field, ct)` | `decimal` | 高精度 `decimal` 零装箱求和（推荐金额/面积） |
| `SumDouble(field, ct)` | `double` | 浮点列零装箱求和 |
| `Average(field, ct)` | `double?` | 数值列零装箱算术平均（无有效值返回 `null`） |
| `MinDecimal` / `MaxDecimal(field, ct)` | `decimal?` | `decimal` 列最小/最大值 |
| `MinDouble` / `MaxDouble(field, ct)` | `double?` | 数值列最小/最大值 |
| `MinDateTime` / `MaxDateTime(field, ct)` | `DateTime?` | 日期列最早/最晚时间 |
| `CountNonEmpty(field, ct)` | `int` | 非空/非空白单元格数量 |
| `CountDistinct(field, ct)` | `int` | 不重复值数量（词典列近 O(1) / 哈希去重） |
| `CountWhere(field, expected, ct)` | `int` | 等于指定值的行数（如 `CountWhere("Status", "已完成")`） |
| `ForEachAsync<T>(action, ct)` | `Task` | 按当前视图顺序流式遍历强类型对象 |
| `GetItemsAsync<T>(ct)` | `Task<List<T>>` | 获取当前视图全部强类型对象快照列表 |
| `StreamItemsAsync<T>(ct)` | `IAsyncEnumerable<T>` | 异步流式枚举当前视图对象（零整表拷贝） |

---

### 10.3 方式三：Code-Behind 事件 `SummaryRequested`

适合传统后台代码页面，支持小数据**同步秒算**与大数据**后台异步防卡顿**无缝切换；用户连续高频点击筛选时，引擎自动取消旧任务的 `CancellationToken`，绝不会出现旧结果反盖新结果：

```csharp
Sheet.SummaryRequested += (_, e) =>
{
    if (e.View.RowCount == 0)
    {
        e.SummaryItem = null;
        return;
    }

    // 5 万行以内直接同步赋值（< 2ms）
    if (e.View.RowCount < 50_000)
    {
        e.SummaryItem = new
        {
            OrderNo = $"共 {e.View.RowCount:N0} 条",
            Quantity = e.View.SumInt64(nameof(Order.Quantity)),
            Amount = e.View.SumDecimal(nameof(Order.Amount))
        };
        return;
    }

    // 5 万 ～ 500 万行交给后台线程算，期间界面 60+ FPS 流畅交互
    e.CalculateInBackground((view, ct) => new
    {
        OrderNo = $"共 {view.RowCount:N0} 条",
        Quantity = view.SumInt64(nameof(Order.Quantity), ct),
        Amount = view.SumDecimal(nameof(Order.Amount), ct)
    });
};
```

---

### 10.4 方式四：手动绑定 `SummaryItem`（千万级分页 / 服务端直出统计）

在 `PagedSheetDataSource` 千万级按需分页模式下，客户端并未加载全表数据，此时由数据库直接 `SELECT COUNT(*), SUM(Amount)` 返回一条统计对象，直接绑定 `SummaryItem` 即可显示：

```xml
<sheet:SpreadsheetVisual ItemsSource="{Binding PagedSource}"
                         Columns="{Binding OrderColumns}"
                         SummaryItem="{Binding ServerSummary}" />
```

```csharp
// 数据库聚合查完直接赋值（属性名与列 BindingPath 一致）
ServerSummary = new OrderSummary
{
    OrderNo = $"数据库总计 {dbTotalRows:N0} 条",
    Amount = dbTotalAmount
};
```

---

### 10.5 汇总行外观样式、运行状态与常见问题

**1）定制汇总行高度与视觉样式（`SummaryRowHeight` / `SummaryRowStyle`）：**

```xml
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}"
                         Controller="{Binding SheetOps}"
                         SummaryRowHeight="34">
    <sheet:SpreadsheetVisual.SummaryRowStyle>
        <Style TargetType="DataGridRow">
            <Setter Property="Background" Value="#1E293B" />
            <Setter Property="Foreground" Value="#38BDF8" />
            <Setter Property="FontWeight" Value="Bold" />
            <Setter Property="FontSize" Value="13" />
        </Style>
    </sheet:SpreadsheetVisual.SummaryRowStyle>
</sheet:SpreadsheetVisual>
```

> 用户也可以在右键「表格设置 → 排版与样式 → 区域切到 **汇总行**」中独立调节汇总行字号、行高与整行/单列对齐并自动持久化。

**2）观测汇总状态与读取当前汇总对象：**
- `IsSummaryRunning`（只读 `bool`）：后台汇总计算进行中为 `True`，可绑定状态栏显示“汇总计算中...”。
- `SummaryResult`（只读 `object?`）：读取当前最终生效的汇总结果对象（无论是声明式、`SummaryCalculator` 还是 `SummaryRequested` 产出）。
- `SummaryError`（只读 `Exception?`）：若回调内部抛异常不会崩溃界面，错误记录于此。

**3）常见避坑提醒：**
- **某列底部没显示值？** 检查返回对象的属性名是否与该列 `BindingPath` **大小写完全一致**（无实体 `DataTable` / `ColumnarSheetTable` 需与列名一致）。
- **汇总文本要按自定义格式显示？** 返回已格式化的 `string`（如 `Amount = $"¥{sum:N2}"`）会原样显示；若返回原始数值（如 `Amount = sum`），控件会自动套用该列的 `StringFormat` 格式化。
- **隐藏某列后汇总行会错位吗？** 不会，底部汇总行与上方数据列/冻结列实时联动，拖列换序、调宽或隐藏列均精确对齐。

---

## 第 11 章：条件样式、选择系统、右键菜单、主题与表格设置

### 11.1 整行条件着色（`RowStyle`）与单列条件着色（`ColumnStyles`）

**XAML 标准 `DataTrigger` 写法**（自动编译为高性能求值器，单列样式优先覆盖整行样式）：

```xml
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}">
    <!-- 整行条件样式 -->
    <sheet:SpreadsheetVisual.RowStyle>
        <Style TargetType="DataGridRow">
            <Style.Triggers>
                <DataTrigger Binding="{Binding Priority}" Value="加急">
                    <Setter Property="Foreground" Value="#FF6B6B" />
                    <Setter Property="Background" Value="#1AFF6B6B" />
                    <Setter Property="FontWeight" Value="SemiBold" />
                </DataTrigger>
            </Style.Triggers>
        </Style>
    </sheet:SpreadsheetVisual.RowStyle>

    <!-- 单列条件样式（x:Key 支持字段名、ColumnKey 或中文列标题） -->
    <sheet:SpreadsheetVisual.ColumnStyles>
        <Style x:Key="OrderStatus" TargetType="DataGridCell">
            <Style.Triggers>
                <DataTrigger Binding="{Binding OrderStatus}" Value="已完成">
                    <Setter Property="Foreground" Value="#22C55E" />
                </DataTrigger>
                <DataTrigger Binding="{Binding OrderStatus}" Value="延期">
                    <Setter Property="Foreground" Value="#F59E0B" />
                    <Setter Property="FontWeight" Value="Bold" />
                </DataTrigger>
            </Style.Triggers>
        </Style>
    </sheet:SpreadsheetVisual.ColumnStyles>
</sheet:SpreadsheetVisual>
```

**C# 极简链式写法（支持强类型 `When<T>` 与按值 `WhenValue`，兼容 `ColumnarSheetTable<T>`）：**

```csharp
// 按值变色
Sheet.ColumnStyles.ForColumn("OrderStatus")
    .WhenValue("已完成", foreground: "#22C55E")
    .WhenValue("延期", foreground: "#F59E0B", background: "#20F59E0B");

// 按复杂业务表达式变色
Sheet.ColumnStyles.ForColumn("Amount")
    .When<OrderItem>(o => o.Amount >= 10_000m, foreground: "#38BDF8", bold: true);
```

### 11.2 选择系统

| 属性 / 方法 | 说明 |
| :--- | :--- |
| `SelectionMode` | `Single`（单选）或 `Extended`（默认，支持 `Ctrl` 跳选、`Shift` 连选、`Ctrl+A` 全选） |
| `IsSelectionEnabled` | 默认 `True`；设为 `False` 禁止任何选区高亮（纯展示看板场景），不影响滚动、排序、筛选与按钮点击 |
| `SelectedItem` / `SelectedIndex` | 当前活动行数据对象与显示行索引（默认双向绑定，支持先赋值后加载数据时自动定位） |
| `SelectedItems` / `GetSelected<T>()` | 当前全部选中行只读集合（可 `Mode=OneWayToSource` 绑定到 VM）；代码提取强类型列表直接调 `Sheet.GetSelected<OrderItem>()` |
| `WheelMovesSelection` | 默认 `True`（单选态滚轮直接切行，多选态自动保选仅滚视口）；设为 `False` 始终仅滚视口 |
| `ScrollIntoView(rowIndex / item)` | 将目标行或对象滚入可见视口 |

### 11.3 自定义右键菜单与 `{sheet:SelectedRow}` / `{sheet:SelectedRows}`

数据行右键菜单（`RowContextMenu`）与表头右键菜单（`ColumnHeaderContextMenu`）均自动跟随当前深/浅色主题。内置两个极简 XAML 标记扩展，告别冗长的 `RelativeSource` 写法：

```xml
<sheet:SpreadsheetVisual.RowContextMenu>
    <ContextMenu>
        <!-- 单行：自动传入右键命中的实体对象（或列式表 RowRef） -->
        <MenuItem Header="查看详情" Command="{Binding OpenDetailCommand}" CommandParameter="{sheet:SelectedRow}" />
        <!-- 多行：自动传入强类型 List<T> 快照（无选中时自动包含右键命中行） -->
        <MenuItem Header="批量打印选中单据" Command="{Binding BatchPrintCommand}" CommandParameter="{sheet:SelectedRows}" />
    </ContextMenu>
</sheet:SpreadsheetVisual.RowContextMenu>
```

> **动态控制菜单项显隐**：监听 `RowContextMenuOpening` 或 `ColumnHeaderContextMenuOpening`，在弹出前根据 `e.RowItem` / `e.Column` 动态启用/隐藏菜单项或置 `e.Cancel = true`。

### 11.4 全局与单表主题切换

```csharp
// 1. 程序启动或点击皮肤按钮时，一键全局切换所有已加载及未来新建的表格（Dark / Light）
LightExcel.Controls.SpreadsheetVisual.SetGlobalTheme(SpreadsheetTheme.Light);
LightExcel.Controls.SpreadsheetVisual.ToggleGlobalTheme();

// 2. 单独覆盖某一张表的主题（仅影响当前表）
Sheet.Theme = SpreadsheetTheme.Dark;
Sheet.ToggleTheme();
```

### 11.5 「表格设置」弹窗与布局记忆持久化

- **`CanUserOpenTableSettings="True"`（默认 `True`）**：右键列头可打开统一双页签「表格设置」弹窗：
  - **Tab 0「排版与样式」**：支持表头 / 数据 / 汇总三区统一及独立字号、行高、水平/垂直对齐、冻结列数、行号、拖列/调宽开关、主题与实时预览（取消自动无痕回滚）。
  - **Tab 1「列管理」**：支持搜索列、勾选显隐、丝滑拖拽调整列序与单列对齐覆盖。
- **代码读写表格设置**：

```csharp
Sheet.OpenTableSettings(initialTab: 0); // 打开弹窗（0=排版，1=列管理）
var cfg = Sheet.GetTableSettings();
cfg.BodyFontSize = 14;
cfg.RowHeight = 32;
cfg.FrozenColumnCount = 2;
Sheet.ApplyTableSettings(cfg, persist: true); // 立即生效并本地持久化
Sheet.ResetTableSettings(persist: true);      // 一键恢复默认
```

- **自动本地记忆规则（`SaveTableSettings="True"`，默认开启）**：
  - 单表页面**免取名**，自动按所在 `Window / Page / UserControl` 类型保存恢复列顺序、显隐与表格设置。
  - **同页多表规范**：同一个页面存在 2 个及以上 `SpreadsheetVisual` 且均开启 `SaveTableSettings="True"` 时，**必须**为每个表格指定唯一的 `x:Name` 或 `SettingsKey`（如 `SettingsKey="Orders.Detail"`），否则会触发重名保护并记录在 `SettingsError` 中。
  - 可在 `App.OnStartup` 调用 `SpreadsheetVisual.PreloadTableSettings()` 提前异步预热本地设置缓存（不调也会在首次使用控件时自动预热）。

---

## 第 12 章：增量变更追踪与写回数据库闭环（增 / 删 / 改全覆盖）

LightExcel 默认关闭变更追踪（关闭时零额外内存与性能开销）；开启后会自动追踪用户通过**格内编辑、粘贴、填充、Delete 清空、勾选/开关/下拉/日期控件交互、代码 `TrySetCellValue`、Undo/Redo** 以及 **集合增行/删行** 产生的全部净增量。

### 12.0 选型指南：4 种接入与落库方式

| 方式 | XAML 写法 | 适用场景 | 怎么读取增量与提交 / 还原 |
| :--- | :--- | :--- | :--- |
| **① 统一中枢 `Controller`（推荐）** | `Controller="{Binding SheetOps}"` | 纯 MVVM 页面，同时用到汇总 / 合并 / 导入导出 | `SheetOps.TrackChanges = true`<br>`SheetOps.GetChanges()` / `AcceptChanges()` / `RejectChanges()` |
| **② 独立绑定 `ChangeTracker`** | `ChangeTracker="{Binding Changes}"` | 纯 MVVM 页面，**只想用变更追踪**（绑上即自动开启追踪，无需再写 `TrackChanges="True"`） | `Changes.GetChanges<Order>()` / `AcceptChanges()` / `RejectChanges()` / `Changes.HasChanges` |
| **③ 极简后台 `TrackChanges="True"`** | `TrackChanges="True"` | Code-Behind 后台代码，**不建任何额外对象**，控件按需内置追踪器 | 直接调控件自身：<br>`Sheet.GetChanges<Order>()` / `Sheet.AcceptChanges()` / `Sheet.RejectChanges()` |
| **④ 即时逐格写库 `CellValueChanged`** | `CellValueChanged="OnCellChanged"` | **改一格立刻 `UPDATE` 落库**（不攒批、无“保存”按钮，也无需开启 `TrackChanges`） | 回调里读取 `e.Item`、`e.ColumnName`、`e.OldValue`、`e.NewValue`、`e.Source` 立即执行单字段更新 |

### 12.1 内置智能去重与状态机规则

无需业务层自己处理脏数据冲突，引擎内置了完整的净变更状态机：

- **改回原值自动清脏**：把 `100` 改成 `200` 再改回（或 `Ctrl+Z` 撤销回）`100`，该字段自动移出脏列表；所有修改都还原后 `HasChanges` 自动归 `False`。
- **新增后继续编辑**：新增行尚未入库，继续编辑它的任意单元格只保留在 `diff.Added` 中，**不会重复出现在 `diff.Modified`**。
- **新增后未保存即删除**：从 `Added` 中直接抵消，**不会出现在 `diff.Deleted`**（避免对数据库里根本不存在的行执行 `DELETE`）。
- **修改后再删除**：自动从 `Modified` 移除并进入 `Deleted`（避免先 `UPDATE` 再 `DELETE`），同时自动记忆删除前被改过字段的数据库原始基线；若后续调用 `RejectChanges()`，不仅将已删行**按原位置精确插回**，还会把删前修改的字段一并恢复到初始原值。
- **可视化未保存标识**：`ShowUnsavedIndicators="True"`（默认）会在未保存的**修改格左上角**绘制极轻的蓝色小三角，在未保存的**新增行最左侧边缘**绘制清晰的绿色细竖条；调用 `AcceptChanges()` 或 `RejectChanges()` 后立即清除。

---

### 12.2 四种接入方式完整写法

#### 方式一：通过统一中枢 `SheetController<T>`（纯 MVVM 推荐）

```xml
<StackPanel Orientation="Horizontal">
    <Button Content="新增订单" Command="{Binding AddOrderCommand}" />
    <Button Content="删除选中" Command="{Binding DeleteSelectedCommand}" />
    <Button Content="保存到数据库" Command="{Binding SaveCommand}" IsEnabled="{Binding SheetOps.HasChanges}" />
    <Button Content="放弃修改" Command="{Binding DiscardCommand}" IsEnabled="{Binding SheetOps.HasChanges}" />
    <TextBlock Text="{Binding SheetOps.ChangedRowCount, StringFormat=待保存 {0} 行}" />
</StackPanel>

<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}"
                         Columns="{Binding OrderColumns}"
                         Controller="{Binding SheetOps}"
                         SelectedItems="{Binding SelectedOrders, Mode=OneWayToSource}"
                         IsReadOnly="False" />
```

```csharp
public SheetController<OrderItem> SheetOps { get; } = new()
{
    TrackChanges = true,
    ShowUnsavedIndicators = true
};
// ViewModel 内调用：
// SheetChangeSet<OrderItem> diff = SheetOps.GetChanges();
// SheetOps.AcceptChanges();
// SheetOps.RejectChanges();
// 细粒度计数：SheetOps.AddedRowCount / ModifiedRowCount / DeletedRowCount / ModifiedCellCount
```

#### 方式二：独立绑定 `ChangeTracker`（不引入 `Controller`）

```xml
<Button Content="保存" Command="{Binding SaveCommand}" IsEnabled="{Binding Changes.HasChanges}" />
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}"
                         ChangeTracker="{Binding Changes}"
                         IsReadOnly="False" />
```

```csharp
public SheetChangeTracker Changes { get; } = new();

// 可监听 Changes.ChangesChanged 刷新命令 CanExecute
// 保存时直接强类型取变更：
SheetChangeSet<OrderItem> diff = Changes.GetChanges<OrderItem>();
// 也可判断某行/某格是否脏：Changes.IsRowDirty(order) / Changes.IsCellDirty(order, nameof(OrderItem.Amount))
Changes.AcceptChanges();
// 放弃修改：
Changes.RejectChanges();
```

#### 方式三：Code-Behind 极简开关 `TrackChanges="True"`（零额外对象）

```xml
<sheet:SpreadsheetVisual x:Name="Sheet"
                         ItemsSource="{Binding Orders}"
                         TrackChanges="True"
                         ShowUnsavedIndicators="True"
                         IsReadOnly="False" />
```

```csharp
// 保存按钮点击
private async void SaveButton_Click(object sender, RoutedEventArgs e)
{
    if (!Sheet.HasChanges) return;
    SheetChangeSet<OrderItem> diff = Sheet.GetChanges<OrderItem>();
    await SaveToDatabaseAsync(diff);
    Sheet.AcceptChanges();
}

// 放弃按钮点击
private void DiscardButton_Click(object sender, RoutedEventArgs e)
    => Sheet.RejectChanges();
```

#### 方式四：即时逐格写库（`CellValueChanged` 全通道事件，改一格立刻存一格）

适合看板/工位终端“离开单元格立即落库”的场景，**无需开启 `TrackChanges`**：

```csharp
// 仅允许更新白名单字段，防止非法列名拼接 SQL
private static readonly HashSet<string> EditableColumns = new(StringComparer.Ordinal)
{
    nameof(OrderItem.Customer), nameof(OrderItem.Quantity),
    nameof(OrderItem.Amount), nameof(OrderItem.OrderDate)
};

Sheet.CellValueChanged += async (_, e) =>
{
    // 跳过 RejectChanges 触发的还原，避免死循环
    if (e.Source == SheetCellChangeSource.Reject) return;
    if (e.Item is not OrderItem order) return;
    if (!EditableColumns.Contains(e.ColumnName)) return;

    // e.Source 精确区分：Edit / Paste / Fill / Clear / Widget / Programmatic / Undo / Redo / Reject
    // e.ColumnName / e.OldValue / e.NewValue / e.RowIndex / e.ColumnIndex
    await UpdateSingleFieldInDbAsync(order.OrderNo, e.ColumnName, e.NewValue);
};
```

---

### 12.3 完整“新增 + 修改 + 删除”前后端操作与数据库事务闭环

#### 1）前端如何触发增、改、删（`ObservableCollection<T>` 自动被追踪）

```csharp
// ① 新增行：直接向 ObservableCollection<T> 添加，立即进入 diff.Added
// （用户随后继续在表格里双击编辑这一行的各个字段，依然归属 diff.Added）
public void AddNewOrder()
{
    Orders.Add(new OrderItem
    {
        OrderNo = $"SO-{DateTime.Now:yyyyMMddHHmmssfff}",
        Customer = "新客户",
        OrderDate = DateTime.Today,
        Quantity = 100,
        Amount = 0m
    });
}

// ② 修改行：用户直接在表格双击编辑 / 粘贴 / 拖拽填充 / 勾选开关 / 下拉选择，自动进入 diff.Modified

// ③ 删除选中行（支持单选与 Ctrl/Shift 多选）：从 ObservableCollection<T> 移除，自动进入 diff.Deleted
public void DeleteSelectedOrders()
{
    // SelectedOrders 为绑定到 SelectedItems（或右键菜单 {sheet:SelectedRows} 传入）的选中集合
    var toDelete = SelectedOrders.Cast<OrderItem>().ToList();
    foreach (var row in toDelete)
    {
        Orders.Remove(row);
    }
}

// ④ 一键放弃全部未保存改动：
//    自动还原所有修改格原值 + 从集合移除所有未保存的新增行 + 把未保存的已删行恢复回集合！
public void DiscardAll() => SheetOps.RejectChanges();
```

#### 2）完整数据库事务写回代码（`INSERT` + 增量 `UPDATE` + `DELETE`，无占位符）

```csharp
private static readonly HashSet<string> AllowedUpdateColumns = new(StringComparer.Ordinal)
{
    nameof(OrderItem.Customer),
    nameof(OrderItem.OrderDate),
    nameof(OrderItem.Quantity),
    nameof(OrderItem.Amount)
};

public async Task<string> SaveChangesToDbAsync()
{
    if (!SheetOps.HasChanges) return "当前没有需要保存的变更。";

    SheetChangeSet<OrderItem> diff = SheetOps.GetChanges();

    await using var conn = new SqliteConnection(_connStr);
    await conn.OpenAsync();
    await using var tx = await conn.BeginTransactionAsync();
    try
    {
        // ① 批量 INSERT 新增行（diff.Added）
        foreach (var item in diff.Added)
        {
            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = """
                INSERT INTO Orders (OrderNo, Customer, OrderDate, Quantity, Amount)
                VALUES (@OrderNo, @Customer, @OrderDate, @Quantity, @Amount)
                """;
            cmd.Parameters.AddWithValue("@OrderNo", item.OrderNo);
            cmd.Parameters.AddWithValue("@Customer", item.Customer);
            cmd.Parameters.AddWithValue("@OrderDate", item.OrderDate.ToString("yyyy-MM-dd"));
            cmd.Parameters.AddWithValue("@Quantity", item.Quantity);
            cmd.Parameters.AddWithValue("@Amount", item.Amount);
            await cmd.ExecuteNonQueryAsync();
        }

        // ② 增量 UPDATE 修改行：只更新真正改过的字段（mod.ChangedFields）
        foreach (var mod in diff.Modified)
        {
            var setClauses = new List<string>();
            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;

            int p = 0;
            foreach (var field in mod.ChangedFields)
            {
                // 白名单校验列名，杜绝 SQL 注入
                if (!AllowedUpdateColumns.Contains(field.ColumnName)) continue;

                string param = $"@p{p++}";
                setClauses.Add($"\"{field.ColumnName}\" = {param}");
                object dbVal = field.NewValue is DateTime dt
                    ? dt.ToString("yyyy-MM-dd")
                    : field.NewValue ?? DBNull.Value;
                cmd.Parameters.AddWithValue(param, dbVal);
            }
            if (setClauses.Count == 0) continue;

            cmd.CommandText = $"UPDATE Orders SET {string.Join(", ", setClauses)} WHERE OrderNo = @key";
            cmd.Parameters.AddWithValue("@key", mod.Item.OrderNo);
            await cmd.ExecuteNonQueryAsync();
        }

        // ③ 批量 DELETE 删除行（diff.Deleted）
        foreach (var item in diff.Deleted)
        {
            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = "DELETE FROM Orders WHERE OrderNo = @key";
            cmd.Parameters.AddWithValue("@key", item.OrderNo);
            await cmd.ExecuteNonQueryAsync();
        }

        await tx.CommitAsync();

        // ④ 事务提交成功后才清脏与撤掉左上角未保存角标
        SheetOps.AcceptChanges();
        return $"保存成功：新增 {diff.Added.Count} 行、修改 {diff.Modified.Count} 行、删除 {diff.Deleted.Count} 行。";
    }
    catch
    {
        await tx.RollbackAsync();
        throw; // 事务失败保留全部脏标记，用户可重试或点击“放弃修改”回滚内存
    }
}
```

> **如果使用 ORM（EF Core / SqlSugar / FreeSql）**：
> - `diff.Added` 直接 `db.Insertable(diff.Added.ToList()).ExecuteCommandAsync()`（或 `dbContext.Orders.AddRange(diff.Added)`）；
> - `diff.Modified` 直接取 `mod.Item` 与 `mod.ChangedFields.Select(f => f.ColumnName)` 做指定列更新；
> - `diff.Deleted` 直接按主键批量删除；全部成功后调 `AcceptChanges()`。

---

### 12.4 不同数据源的增删改追踪全支持说明

| 数据源类型 | 单元格修改追踪 & `RejectChanges` | 增行 / 删行追踪 & 精确原位回滚 |
| :--- | :--- | :--- |
| **`ObservableCollection<T>`** | ✅ 全自动追踪 + 原地还原 | ✅ `Add` / `Remove` 自动进入 `diff.Added` / `diff.Deleted`；`RejectChanges()` 撤回新增行、**按删除前精确原索引插回已删行**，并还原删前对字段的未保存修改 |
| **`ColumnarSheetTable<T>`（强类型列式表）** | ✅ 零全表分配按行索引追踪；`GetChanges<T>()` **仅对有变更的行按需物化强类型实体**；`RejectChanges()` 原地还原列式缓冲区 | ✅ **全面支持 `AddRow` / `AppendRow` / `RemoveRowAt` / `Where(...).Delete()` / `Clear()`**！删行前自动拍下被删行原始快照（自动回滚删前编辑），剩余脏行索引按 $O(\log k)$ 二分实时重映射；未开启 `TrackChanges` 时零开销；`RejectChanges()` 撤回新增并按原索引插回已删行 |
| **无实体 `ColumnarSheetTable` / `DataTable`** | ✅ 用非泛型 `GetChanges()` 获取 `SheetChangeSet` | ✅ 无实体 `ColumnarSheetTable` 同样完整追踪 `Added`（`ColumnarSheetTable.RowRef`）与 `Deleted`（`IDictionary<string, object?>` 列名快照，删行后仍可按列名读取主键执行 `DELETE`），并支持 `RejectChanges()` 完整原位回滚 |

**无实体 `ColumnarSheetTable` / `DataTable` 非泛型增删改完整写库示例：**

```csharp
SheetChangeSet diff = Sheet.GetChanges();

// 1. 新增行（强类型模式为 T，无实体列式表为 RowRef，DataTable 为 DataRowView）
foreach (object added in diff.Added)
{
    if (added is ColumnarSheetTable.RowRef rowRef && rowRef.IsValid)
    {
        object? orderNo = rowRef["order_no"];
        // 按 table.ColumnNames 拼装参数化 INSERT INTO ...
    }
}

// 2. 修改行（仅更新真正改动的列）
foreach (SheetRowChange mod in diff.Modified)
{
    object? key = mod.Item switch
    {
        ColumnarSheetTable.RowRef rowRef => rowRef["order_no"],
        System.Data.DataRowView drv => drv["OrderNo"],
        _ => null
    };
    foreach (SheetFieldChange field in mod.ChangedFields)
    {
        // field.ColumnName, field.OriginalValue, field.NewValue
    }
}

// 3. 删除行（强类型列式表为 T，无实体列式表自动保留 IDictionary<string, object?> 快照）
foreach (object deleted in diff.Deleted)
{
    object? key = deleted switch
    {
        IDictionary<string, object?> snap => snap["order_no"],
        System.Data.DataRowView drv => drv["OrderNo"],
        _ => null
    };
    // DELETE FROM ... WHERE order_no = @key
}
```

---

## 第 13 章：千万级大数据引擎：`ColumnarSheetTable` 与 `PagedSheetDataSource`

### 13.1 `ColumnarSheetTable`（百万～500 万行纯内存极速引擎）

普通 C# 对象集合每行会分配对象头 + 多个 `string` 引用，200 万行×100 列极易吃掉数 GB 内存并触发长时间 Gen2 GC 卡顿。`ColumnarSheetTable` 采用 **列式存储 + 自适应无损压缩**（1B/2B 词典、定点数整数、UTF-8 连续 Arena、常量列 0 字节折叠），**几乎零 GC 托管引用**，且原生支持排序、筛选、编辑、撤销、合并、汇总、变更追踪与 Excel 导出。

**三种一行加载方式：**

```csharp
// 方式 1：强类型模型直读 IDataReader（零 POCO 分配，保留强类型智能提示，最推荐！）
ColumnarSheetTable<OrderItem> table = await Task.Run(() =>
{
    using var reader = cmd.ExecuteReader();
    return ColumnarSheetTable<OrderItem>.Load(reader, cancellationToken: ct);
});
Sheet.ItemsSource = table;

// 方式 2：无实体动态直读 IDataReader（报表列动态变化、不想建 Model 类时用；不配 Columns 自动成列）
ColumnarSheetTable dynamicTable = ColumnarSheetTable.Load(reader);
Sheet.ItemsSource = dynamicTable;

// 方式 3：已有 List<T> 业务算完后一键压进列式表省内存
ColumnarSheetTable<OrderItem> packed = ColumnarSheetTable<OrderItem>.From(orderList);
Sheet.ItemsSource = packed;
```

**实测数据（真实 1.42 GB SQLite，200 万行 × 100 列 = 2 亿格）：**
- 托管纯数据占用约 **~427 MB**（对比传统 POCO 估算 ~6+ GB，**节省 10×～15× 内存**），GC 托管对象引用几乎为 0，200 万行 20 列 8 并发读取仅约 **6 秒**，等值筛选 **~2 ms**。

### 13.2 LINQ 风格零装箱增删改查与内存紧缩

```csharp
// 1. 零装箱条件筛选与批量修改
table.Where(o => o.Priority == "加急" && o.Amount > 1000m)
     .Set(o => o.OrderStatus, "优先排产");

// 2. 零装箱统计
decimal total = table.Where(o => o.OrderStatus == "已完成").Sum(o => o.Amount);
int custCount = table.DistinctCount(o => o.CustCode);

// 3. 新增与删除行
table.AddRow(new OrderItem { OrderNo = "SO-NEW-01", Amount = 500m });
table.Where(o => o.OrderStatus == "已作废").Delete();

// 4. 批量删改后显式紧缩并回收 LOH（适合 8GB 工控机）
table.Compact(compactLoh: true);
```

### 13.3 `PagedSheetDataSource`（500 万 ～ 亿级行 LRU 按需分页）

当单表超过千万行且无需一次全量加载到内存时，实现 `ISheetPageProvider` 并用 `PagedSheetDataSource` 接入统一的 `ItemsSource`：

```csharp
public sealed class OrderPageProvider : ISheetPageProvider
{
    public int RowCount => 10_000_000;
    public int ColumnCount => 10;

    public async ValueTask<object?[,]> FetchPageAsync(int startRow, int rowCount, CancellationToken ct)
    {
        // 按 startRow / rowCount 分页查询数据库，返回 rowCount × ColumnCount 二维数组
        return await QueryPageFromDbAsync(startRow, rowCount, ct);
    }
}

// 直接赋给 ItemsSource（视口滚动自动 LRU 缓存与按需拉页，内存恒定 ~20MB）
Sheet.ItemsSource = new PagedSheetDataSource(new OrderPageProvider(), pageSize: 256, maxCachedPages: 32);
```

> **边界提示**：分页模式主打千万级超低内存只读浏览，不直接做全表本地内存排序/筛选（推荐将排序/筛选条件拼入 SQL `WHERE / ORDER BY` 后重新创建 `PagedSheetDataSource` 赋值）。

---

## 第 14 章：Excel (`.xlsx`) 与 CSV 导入导出

需引用 `LightExcel.DataExchange` 并 `using LightExcel.DataExchange;`。

### 14.1 三种导出/导入调用入口

| 调用入口 | 适用场景 | 示例 |
| :--- | :--- | :--- |
| **`SheetController` 扩展（推荐纯 MVVM）** | ViewModel 零接触控件 | `await SheetOps.ExportViewAsync(opt);`<br>`await SheetOps.ExportSourceAsync(opt);`<br>`await SheetOps.ImportAsync(rows => SourceOrders = rows);` |
| **控件扩展（Code-Behind）** | 直接在窗口/页面代码调用 | `await Sheet.ExportAsync(path, opt);`<br>`await Sheet.ImportAsync<OrderItem>(path, rows => Orders = rows);` |
| **静态 `SpreadsheetFiles`（无控件后台）** | 后台任务/服务层批量生成报表 | `await SpreadsheetFiles.ExportAsync(columns, list, path, opt);`<br>`await SpreadsheetFiles.ImportAsync<OrderItem>(columns, path, rows => ...);` |

### 14.2 导出样式模式与高级能力

```csharp
await SheetOps.ExportViewAsync(new FileExportOptions
{
    Overwrite = true,
    // LightPrint（默认）：打印友好浅底 + 保留页面条件色、对齐、边框、列宽与数字/日期格式
    // MatchView：1:1 严格还原页面深/浅色完整主题
    // None：极限吞吐纯数据导出（适合百万行快速落盘）
    StyleMode = XlsxStyleMode.LightPrint,
    FreezePanes = true,                       // 自动冻结表头与冻结列
    CellMergeMode = CellMergeExportMode.CurrentView, // Flat(平铺) / CurrentView(按当前视图合并) / SpecifiedRanges
    ExcludeActionColumns = true,              // 自动排除按钮等纯操作列
    IncludeProgressBars = true,               // 进度条列写入 Excel 原生 DataBar
    IncludeDataValidations = true,            // 下拉列写入 Excel 原生下拉列表、日期列写入日期校验
    IncludeImages = true,                     // 图片列按内容哈希去重真实嵌入单元格
    UseToggleDisplayText = true,              // 开关列导出“● 开 / ○ 关”直观文字
    UseCheckBoxSymbols = true                 // 勾选列导出“☑ / ☐”直观符号
});
```

### 14.3 CSV 与带合并单元格的 XLSX 导入

```csharp
// 1. 导入带合并单元格的 XLSX：自动把合并块内空白格补全为主格值（防非空属性报错）
await SheetOps.ImportAsync(rows => SourceOrders = rows, new FileImportOptions
{
    ExpandMergedValues = true
});

// 2. 同时读取 XLSX 数据值与合并范围元数据（用完需 Dispose）
using var res = await SheetOps.ImportWithCellMergesAsync(xlsxPath, new FileImportOptions { ExpandMergedValues = true });
IReadOnlyList<SheetMergeRange> importedMerges = res.CellMerges;

// 3. 导出/导入 CSV
await SheetOps.ExportViewAsync(csvPath, new FileExportOptions { Format = SpreadsheetFileFormat.Csv, Overwrite = true });
await SheetOps.ImportAsync(rows => SourceOrders = rows, new FileImportOptions { Format = SpreadsheetFileFormat.Csv });
```

### 14.4 `FileImportOptions` 常用选项速查

| 选项 | 默认值 | 说明 |
| :--- | :--- | :--- |
| `Format` | `Xlsx` | `Xlsx` 或 `Csv` |
| `WorksheetName` | `null` | 工作表名（`null` 读首张表） |
| `FirstRowIsHeader` / `HeaderRowCount` | `true` / `1` | 表头开关与多级表头层数 |
| `ColumnMatching` | `Header` | `Header`（按列标题匹配）或 `Position`（按列顺序匹配） |
| `ExpandMergedValues` | `false` | `true` 时自动将 XLSX 合并范围内的空白格补为主格值 |
| `ImportImages` | `true` | 读取 Excel 锚定图与 WPS `=DISPIMG` 单元格嵌图 |
| `MaxRows` / `MaxColumns` / `MaxCells` | `2,000,000` / `1,024` / `1亿` | 超限直接报错不静默截断，保护内存安全 |

---

## 第 15 章：多表并发、共享内存预算与 72 小时耐力实测

### 15.1 一个程序使用多张报表的最佳实践

1. **共享内存预算**：所有 `SpreadsheetVisual` 默认共享同一个 `EngineMemoryBudget.Shared`，全局自动约束文本/绘制缓存与撤销栈上限，防止多 Tab 同时打开撑爆内存。
2. **布局记忆标识**：同一页面有多张表且开启 `SaveTableSettings="True"` 时，务必设置唯一 `x:Name` 或 `SettingsKey`。
3. **页面隐藏自动休眠**：当 Tab 切换隐藏或窗口最小化时，引擎自动延后释放重型缓存并保留轻量视觉树，切回瞬间无白屏闪烁。

### 15.2 72 小时（3 天）6 路并发工业级耐力实测

LightExcel 在可见桌面真实 WPF 渲染模式下，完成了满 **72.00 小时（4,320 分钟）**、**6 路独立高压进程并发**测试：

[![72 小时耐力测试最后一小时的百万行滚动实拍](docs/endurance-72h-report/screenshots/soak02_h71.png)](docs/endurance-72h-report/screenshots/soak02_h71.png)

截图来自 v3.1.23 的耐力测试。[查看详细报告](docs/endurance-72h-report/72h-endurance-report.md)

| 指标 | 72 小时实测结果 |
| :--- | :--- |
| 累计执行操作 (`OpsTotal`) | **58.70 亿次**（含 57.64 亿格 XLSX/CSV 往返、5,383 万次百万行滚动、78.5 万次控件建删） |
| 累计业务/内存/布局断言 | **1,687.8 万次全部通过** |
| 崩溃 / 进程重启 / 内存泄漏 | **0 崩溃 / 0 重启 / 0 泄漏**（6/6 进程退出时 `EngineReservedBytes` 归 `0` 字节） |
| 百万行 + `RowStyle` 连续滚动收官帧率 | **262.0 FPS**（P95 帧耗时 **6.89 ms**） |
| 4 表同屏并发 + 主题/DPI 切换收官帧率 | **154.5 FPS**（Visual 节点数 72 小时全程恒定 `24`） |

---

## 第 16 章：`SpreadsheetVisual` 全量 API 速查与常见问题（FAQ）

### 16.1 整表属性速查（按模块分组）

| 分类 | 属性名 | 默认值 | 说明 |
| :--- | :--- | :--- | :--- |
| **核心绑定** | `ItemsSource` / `Columns` / `Controller` | `null` / 空 / `null` | 统一数据源、统一列/多级表头、统一运行期数据操作中枢 |
| **核心绑定** | `AutoGenerateColumns` / `Items` | `true` / 只读视图 | 未定义 `Columns` 时自动成列；`Items` 返回当前筛选排序后视图 |
| **交互开关** | `IsReadOnly` / `CanUserCopyPaste` | `true` / `false` | 格内编辑与剪贴板复制粘贴开关 |
| **交互开关** | `CanUserSortColumns` / `CanUserFilterColumns` / `CanUserFind` | `true` / `true` / `true` | 排序、表头筛选、`Ctrl+F` 查找开关 |
| **交互开关** | `CanUserReorderColumns` / `CanUserResizeColumns` / `CanUserHideColumns` | `true` / `true` / `true` | 拖列换序、拖宽与列显隐权限 |
| **交互开关** | `CanUserOpenTableSettings` / `SaveTableSettings` / `SettingsKey` | `true` / `true` / `""` | 统一「表格设置」弹窗与自动本地持久化 |
| **选择与滚动** | `SelectionMode` / `IsSelectionEnabled` / `WheelMovesSelection` | `Extended` / `true` / `true` | 多选模式、是否允许选中、滚轮切行开关 |
| **选择与滚动** | `SelectedItem` / `SelectedItems` / `SelectedIndex` / `SelectedRange` / `SelectedRanges` | `null` / 空 / `-1` | 单行/多行/矩形选区双向或回写绑定 |
| **选择与滚动** | `HorizontalScrollBarVisibility` / `VerticalScrollBarVisibility` | `Auto` / `Auto` | 滚动条显示策略 |
| **外观与尺寸** | `Theme` / `DefaultTheme`（静态） | `Dark` | 单表主题与全局默认主题 |
| **外观与尺寸** | `RowHeight` / `ColumnHeaderHeight` / `SummaryRowHeight` / `ColumnWidth` | 主题默认 | 数据行高、表头高、汇总行高与默认列宽 |
| **外观与尺寸** | `FontSize` / `HeaderFontSize` / `Foreground` / `HeaderForeground` | 主题默认 | 数据与表头字号及前景色 |
| **外观与尺寸** | `RowBackground` / `AlternatingRowBackground` / `CornerRadius` | 主题默认 / `0` | 奇偶行底色与外框圆角 |
| **外观与尺寸** | `HorizontalContentAlignment` / `VerticalContentAlignment` | `Left` / `Center` | 整表内容主对齐方式 |
| **外观与尺寸** | `FrozenColumnCount` / `ShowRowNumbers` | `0` / `true` | 左侧冻结列数与行号列显隐 |
| **样式与菜单** | `RowStyle` / `ColumnStyles` / `ColumnHeaderStyle` / `SummaryRowStyle` | `null` / 空 | 行/列/表头/汇总行 WPF 样式与条件着色 |
| **样式与菜单** | `RowContextMenu` / `ColumnHeaderContextMenu` | `null` | 自定义数据行与列头右键菜单 |
| **合并与汇总** | `IsAutoMergeEnabled` / `CanUserMergeCells` / `MergeKeyPath` / `CellMergesSource` / `CellMergeRules` / `MergedCellStyle` | `false` / `false` / `""` / `null` | 自动合并、手动合并、主键、持久化集合、MVVM 流式规则与全局合并样式 |
| **合并与汇总** | `SummaryCalculator` / `SummaryItem` / `SummaryResult` / `IsSummaryRunning` | `null` / `false` | MVVM 汇总计算器、手动汇总行对象、计算结果与运行状态 |
| **查询与撤销** | `Filter` / `IsFilterIndexEnabled` / `FilterExecutionMode` | `null` / `false` / `Auto` | 筛选条件与查询索引 |
| **查询与撤销** | `IsUndoEnabled` / `UndoLimit` / `CanUndo` / `CanRedo` | `true` / `100` / `false` | 多步撤销与重做 |
| **验证与追踪** | `IsDataValidationEnabled` / `HasValidationErrors` / `ValidationErrorProvider` / `ValidationIndicatorStyle` | `true` / `false` / `null` | WPF 数据验证状态与自定义提供器 |
| **验证与追踪** | `TrackChanges` / `ShowUnsavedIndicators` / `ChangeTracker` / `HasChanges` / `ChangedRowCount` | `false` / `true` / `null` / `false` / `0` | 增量变更追踪与未保存角标 |
| **运行态与错误** | `DataRowCount` / `DataColumnCount` / `FirstVisibleRow` / `VisibleRows` / `IsEditing` / `IsClipboardBusy` | 只读 | 当前视图规模、视口位置与忙状态 |
| **运行态与错误** | `EditError` / `FilterError` / `ClipboardError` / `UndoError` / `CellMergeError` / `SummaryError` / `SettingsError` / `RowStyleError` | `null` | 各子系统最近一次错误信息（不崩溃，便于绑定状态栏提示） |

### 16.2 常用事件速查

| 事件 | 触发时机 |
| :--- | :--- |
| `SelectionChanged` | 活动行或选区变化后（此时 `SelectedItem`/`SelectedIndex`/`SelectedItems` 已更新） |
| `BeginningEdit` / `PreparingCellForEdit` / `CellEditEnding` / `EditFailed` | 单元格编辑全生命周期 |
| `CellValidating` | 写入前硬校验拦截（`e.Cancel = true` 阻止写入） |
| `CellValueChanged` | 全通道写入完成后统一通知（含 `Edit`/`Paste`/`Fill`/`Clear`/`Widget`/`Programmatic`/`Undo`/`Redo`/`Reject`） |
| `ValidationErrorsChanged` | 单元格验证错误集合发生变化 |
| `CellButtonClicked` | `SheetButtonColumn` 按钮被点击 |
| `CellsMerging` / `CellMergeChanged` | 手动合并前拦截与合并状态变更通知 |
| `SummaryRequested` | 需要计算底部汇总行时触发（支持同步与 `CalculateInBackground`） |
| `RowContextMenuOpening` / `ColumnHeaderContextMenuOpening` | 右键菜单弹出前（可动态调整菜单项或取消弹出） |
| `TableSettingsChanged` / `DefaultThemeChanged`（静态） | 用户确认修改/重置表格设置或切换全局主题后 |
| `ViewChanged` / `FilterFailed` / `ClipboardOperationFailed` | 视图行序/数量变化、筛选或剪贴板异常通知 |

### 16.3 常见问题排查（FAQ）

1. **为什么单元格双击进不了编辑？**
   - 检查整表是否设置了 `IsReadOnly="False"`（默认 `True`），以及目标列 `SheetColumn.IsReadOnly` 是否为 `False`，且底层属性是否拥有 `public set`。
2. **为什么开启 `SaveTableSettings` 后打开页面报重名异常？**
   - 同一个 `Window`/`Page`/`UserControl` 内放了多个表格控件，必须给每个表格设置唯一的 `x:Name` 或显式 `SettingsKey`（不需要记忆的表设为 `SaveTableSettings="False"`）。
3. **导入包含合并单元格的 Excel 时报“空值需要可空属性”？**
   - Excel 规范中合并区域的非首格为空值；传入 `new FileImportOptions { ExpandMergedValues = true }` 即可自动用主格值补齐空白格再反序列化。
4. **为什么多选后滚动鼠标滚轮不会清除我的多选？**
   - 这是内置保护设计：单选态下 `WheelMovesSelection="True"` 会随滚轮切换选中行；当已用 `Ctrl`/`Shift` 选中多行时，滚轮自动退化为仅滚动视口，避免误清多选。
5. **改了 `List<T>` 里的对象属性，页面没自动更新怎么办？**
   - 推荐模型实现 `INotifyPropertyChanged` 并用 `ObservableCollection<T>`；若外部静默批量改了普通 `List<T>`，调用 `Sheet.Items.Refresh()`（若开启了筛选再调 `await Sheet.RefreshFilterAsync()`）即可立即同步。
6. **在 MVVM 中怎么把选中行传给右键菜单命令，又不写超长 `RelativeSource`？**
   - 单行直接写 `CommandParameter="{sheet:SelectedRow}"`，多行直接写 `CommandParameter="{sheet:SelectedRows}"`。
7. **200 万行数据如何把内存压到 100 MB 以内且毫秒级筛选？**
   - 用 `ColumnarSheetTable<T>.Load(reader)` 替代 `ObservableCollection<T>` 直读数据库，直接赋值给 `ItemsSource` 即可，其余排序、筛选、汇总、合并、变更追踪与导出 API 全部无缝复用。
8. **怎么在后台线程导出或统计，避免跨线程异常？**
   - 导出直接 `await SheetOps.ExportViewAsync()` 或 `await Sheet.ExportAsync()`（内置异步流式写盘）；自定义统计请优先放在 `SummaryCalculator` / `SheetViewContext` 或先在 UI 线程拷贝快照再进后台线程。
9. **合并单元格开启后，会改掉我底层集合里的金额或字段值吗？**
   - 不会。所有自动合并、手动合并、公式 `Sum/Average/Compute` 均只作用于显示层与合并导出层，原始明细对象丝毫不变。
10. **代码修改表格后，如何一键写回数据库并清除蓝色未保存角标？**
    - 开启 `SheetOps.TrackChanges = true`，保存时调 `var diff = SheetOps.GetChanges()` 在数据库事务内执行 `diff.Modified` / `diff.Added` / `diff.Deleted`，事务提交后调用 `SheetOps.AcceptChanges()` 即可清脏。
