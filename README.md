# LightExcel 3.2.4 开发与使用手册

**LightExcel** 是面向工业软件、MES/ERP、报表与大数据桌面端的高性能 WPF 电子表格控件，基于原生 `DrawingVisual` 虚拟化渲染内核打造，支持 **`.NET 8 / 9 / 10+` 与 `.NET Framework 4.8` 双框架**，提供贴近 WPF `DataGrid` 的开发体验，同时具备百万～千万级流畅滚动、零装箱列式存储、多级表头、强类型公式合并、增量写回数据库与 1:1 Excel 导入导出能力。

`LightExcel.StandardWpf` 是 `LightExcel.Core` 和 `LightExcel.DataExchange` 的 WPF 演示项目。运行演示需要 Windows x64 和 .NET 10 SDK。

1. 在 Visual Studio 打开 `LightExcel.StandardWpf.slnx`，生成项目。也可在仓库根目录运行 `dotnet build -c Release`。
2. 下载并解压基础示例库，将 `corrugated.db` 放入 `LightExcel.StandardWpf.exe` 同级的 `data` 文件夹。[下载基础示例库](https://github.com/hu-xiao-tian/LightExcel.StandardWpf/releases/download/test-data-corrugated-2m/corrugated.zip)
3. 如需运行 200 万行演示，将解压得到的 `corrugated-2m.db` 也放入该文件夹。[下载 200 万行压测库](https://github.com/hu-xiao-tian/LightExcel.StandardWpf/releases/download/test-data-corrugated-2m/corrugated-2m.zip)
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
- [第 12 章：增量变更追踪与写回数据库闭环](#第-12-章增量变更追踪与写回数据库闭环)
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
  <PackageReference Include="LightExcel.Core" Version="3.2.4" />
  <!-- 需要 Excel / CSV 导入导出时再引用 -->
  <PackageReference Include="LightExcel.DataExchange" Version="3.2.4" />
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

LightExcel 合并引擎坚持**“只合并显示与导出，绝不破坏底层原始明细数据”**原则，支持 4 种合并能力自由组合。

### 9.1 自动合并指定列（相邻同值 / 层级依赖）

开启 `IsAutoMergeEnabled="True"`，在列上配置 `MergePolicy`：

```xml
<sheet:SpreadsheetVisual ItemsSource="{Binding Orders}" IsAutoMergeEnabled="True">
    <sheet:SpreadsheetVisual.Columns>
        <!-- 相邻同值自动合并 -->
        <sheet:SheetColumn Header="订单日期" BindingPath="OrderDate" MergePolicy="SameValue" Width="110" />
        <!-- 仅在“订单日期”处于同一合并组内时，再合并客户编码 -->
        <sheet:SheetColumn Header="客户编码" BindingPath="CustCode" MergePolicy="WithinParentGroup" MergeParentPath="OrderDate" Width="100" />
        <sheet:SheetColumn Header="客户名称" BindingPath="CustName" MergePolicy="WithinParentGroup" MergeParentPath="CustCode" Width="150" />
    </sheet:SpreadsheetVisual.Columns>
</sheet:SpreadsheetVisual>
```

### 9.2 手动固定合并与 `IsRowKey` 主键持久化

1. 在主键列上标记 `IsRowKey="True"`（无需再手写整表 `MergeKeyPath`），并开启 `CanUserMergeCells="True"`。
2. 用户框选区域右键即可执行“合并单元格 / 取消合并”，或在代码里调用 `MergeCellsAsync` / `UnmergeCellsAsync`：

```csharp
// 合并第 0~2 行、第 1~2 列
Guid mergeId = await Sheet.MergeCellsAsync(new SheetMergeRange(0, 1, 3, 2));

// 拦截非法合并（如跨部门禁止合并）
Sheet.CellsMerging += (_, e) =>
{
    if (e.Range.ColumnCount > 2) e.Cancel = true;
};

// 持久化：保存/恢复固定合并列表（配合 IsRowKey，筛选或排序后仍自动精准跟随原行）
var saved = await Sheet.CaptureCellMergesAsync();
Sheet.CellMergesSource = saved;
```

### 9.3 MVVM 流式条件合并 + 四则运算汇总（支持强类型 `o => o.字段`）

通过 `Controller.Merge(...)` 或 `CellMergeRules` 绑定，可在不修改原数据的前提下，对合并块实时计算 **求和 (`Sum`)、连减 (`Subtract`)、连乘 (`Multiply`)、连除 (`Divide`)、均值 (`Average`)、最值 (`Min`/`Max`)、计数 (`Count`)** 或任意自定义 **`Compute`** 文本：

```csharp
// 方式 1：通过 SheetController<T>（推荐）
SheetOps.Merge(m => m
    // 按“优先级”相邻同值分组：主列保留原文，状态列自定义文案，长/宽实时求和
    .WhenSame(o => o.Priority, g => g
        .Merge(o => o.Priority)
        .Merge(o => o.OrderStatus).Compute(rows => $"同优先级 {rows.Count} 单")
        .Merge(o => o.Amount).Sum(format: "合计 #,##0.00")
            .Style(s => { s.Foreground = Brushes.Gold; s.FontWeight = FontWeights.Bold; }))
    // 按“客户”相邻同值分组：对金额求平均值
    .WhenSame(o => o.Customer, g => g
        .Merge(o => o.Customer)
        .Merge(o => o.Quantity).Average(format: "均 #,##0")));

// 方式 2：直接 MVVM 绑定 CellMergeRules="{Binding MergeRules}"（设为 null 立即清除）
MergeRules = SheetCellMergeRules.Create<OrderItem>(m => m
    .WhenSame(o => o.Customer, g => g.Merge(o => o.Amount).Sum(format: "合计 0.00")));
```

### 9.4 二维矩形 `Grid` 合并与定点大块合并

```csharp
SheetOps.Merge(m => m
    // 1. 高优定点多行×多列占坑块（不会被低优规则覆盖）
    .Merge(startRow: 0, rowCount: 3, o => o.CustCode, o => o.CustName)
    // 2. 多列区域横纵二维智能矩形合并（自动避让高优块，杜绝梯形/L 形非法合并）
    .Grid(o => o.Salesman, o => o.OrderStatus, o => o.Plant, o => o.Priority)
        .Direction(SheetMergeDirection.HorizontalFirst));
```

### 9.5 全局合并样式（`MergedCellStyle`）

```csharp
Sheet.MergedCellStyle = new SheetMergedCellStyle
{
    FontSize = 14,
    FontWeight = FontWeights.SemiBold,
    Foreground = Brushes.DeepSkyBlue,
    HorizontalContentAlignment = HorizontalAlignment.Center,
    VerticalContentAlignment = VerticalAlignment.Center
};
```

> 单条规则调用 `.Style(...)` 时仅覆写指定字段，其余字段自动回退到全局 `MergedCellStyle`。调用 `Sheet.TryGetMergedDisplayText(row, col, out string text)` 可读取合并块最终显示文本。

---

## 第 10 章：底部实时汇总行

底部汇总行固定停靠在表格底部，随**筛选、排序、编辑、增删数据**自动重算，支持三种方式（由简到繁）：

### 方式一：声明式列汇总（零 C# 代码，最简推荐）

在列上直接写 `SummaryType` / `SummaryText` / `SummaryFormat`，控件自动显示底部汇总行并零装箱实时计算：

```xml
<sheet:SheetColumn Header="订单号" BindingPath="OrderNo" SummaryText="合计" Width="130" />
<sheet:SheetColumn Header="单数" BindingPath="OrderNo" SummaryType="Count" SummaryFormat="共 {0:N0} 单" Width="100" />
<sheet:SheetColumn Header="总金额" BindingPath="Amount" SummaryType="Sum" SummaryFormat="{}{0:N2}" HorizontalContentAlignment="Right" Width="120" />
<sheet:SheetColumn Header="平均单价" BindingPath="UnitPrice" SummaryType="Average" SummaryFormat="均 {0:N2}" HorizontalContentAlignment="Right" Width="100" />
```

### 方式二：MVVM 零装箱计算器（`Controller.SetSummary` 或 `SummaryCalculator`）

适合跨列公式（如 `总金额 / 总面积`、`良率 = 1 - 废品 / 总数`）或复杂条件计数。`SheetViewContext` 针对 `ColumnarSheetTable` 与 `ObservableCollection<T>` 均走零装箱直通聚合：

```csharp
// 挂在 SheetController 上（或直接赋值给 ViewModel 的 SummaryCalculator 属性）
SummaryCalculator = SheetSummaryCalculator.Create((view, ct) =>
{
    long finish = view.SumInt64("FinishNum", ct);
    long scrap = view.SumInt64("ScrapNum", ct);
    decimal totalAmt = view.SumDecimal("Amount", ct);
    double yield = finish + scrap > 0 ? (double)finish / (finish + scrap) : 0;

    return new
    {
        OrderNo = $"共 {view.RowCount:N0} 条",
        FinishNum = finish,
        ScrapNum = scrap,
        Amount = totalAmt,
        YieldRate = $"{yield:P2}"
    };
});
```

**`SheetViewContext` 常用内置零装箱方法**：`RowCount`、`SumInt64`、`SumDecimal`、`SumDouble`、`Average`、`MinDecimal`/`MaxDecimal`、`MinDouble`/`MaxDouble`、`MinDateTime`/`MaxDateTime`、`CountWhere<T>`、`DistinctCount`。

### 方式三：Code-Behind 事件（`SummaryRequested`）

```csharp
Sheet.SummaryRequested += (_, e) =>
{
    // 小数据直接同步赋值
    if (e.View.RowCount < 50_000)
    {
        e.SummaryItem = new { OrderNo = $"共 {e.View.RowCount} 行", Amount = e.View.SumDecimal("Amount") };
        return;
    }
    // 百万级数据放到后台线程算，自动防重入取消，零卡顿
    e.CalculateInBackground((view, ct) => new
    {
        OrderNo = $"共 {view.RowCount:N0} 行",
        Amount = view.SumDecimal("Amount", ct)
    });
};
```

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

## 第 12 章：增量变更追踪与写回数据库闭环

开启变更追踪后，LightExcel 会自动记录用户通过**格内编辑、粘贴、填充、Delete、勾选/开关/下拉/日期交互、代码 `TrySetCellValue`、Undo/Redo** 以及 **`ObservableCollection` 增删行**产生的所有净增量：

- **默认关闭零开销**（未启用时不占任何额外内存）。
- **智能自洁**：如果用户把 `100` 改成 `200`，又改回（或 `Ctrl+Z` 撤销回）`100`，该格自动从脏列表移除，全部还原后 `HasChanges` 自动回到 `False`。
- **可视化未保存角标**：`ShowUnsavedIndicators="True"`（默认）会在未保存的修改格左上角绘制极轻的蓝色小三角，保存后调用 `AcceptChanges()` 立即消失。

### 12.1 完整事务写回数据库实战（SQLite / SQL Server 通用模式）

```csharp
// 1. 启用追踪（使用 SheetController 时直接设 TrackChanges = true；也可单独绑定 ChangeTracker）
public async Task<string> SaveChangesToDbAsync()
{
    if (!SheetOps.HasChanges) return "当前没有需要保存的修改。";

    // 获取净变更集：只包含真正发生变化的 Modified / Added / Deleted 行
    SheetChangeSet<OrderItem> diff = SheetOps.GetChanges();

    await using var conn = new SqliteConnection(_connStr);
    await conn.OpenAsync();
    await using var tx = await conn.BeginTransactionAsync();
    try
    {
        // ① 增量 UPDATE：只更新真正改过的字段（diff.Modified[i].Fields）
        foreach (var mod in diff.Modified)
        {
            var setClauses = new List<string>();
            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;

            int p = 0;
            foreach (var field in mod.Fields)
            {
                // field.FieldName = 列名，field.OriginalValue = 原值，field.NewValue = 新值
                string param = $"@p{p++}";
                setClauses.Add($"\"{field.FieldName}\" = {param}");
                cmd.Parameters.AddWithValue(param, field.NewValue ?? DBNull.Value);
            }
            cmd.CommandText = $"UPDATE Orders SET {string.Join(", ", setClauses)} WHERE OrderNo = @key";
            cmd.Parameters.AddWithValue("@key", mod.Item.OrderNo);
            await cmd.ExecuteNonQueryAsync();
        }

        // ② 批量 INSERT（diff.Added）与 DELETE（diff.Deleted）
        foreach (var added in diff.Added) { /* INSERT INTO Orders ... */ }
        foreach (var deleted in diff.Deleted) { /* DELETE FROM Orders WHERE OrderNo = @key */ }

        await tx.CommitAsync();

        // ③ 数据库事务提交成功后，再清空脏标记与左上角未保存角标
        SheetOps.AcceptChanges();
        return $"保存成功：修改 {diff.Modified.Count} 行、新增 {diff.Added.Count} 行、删除 {diff.Deleted.Count} 行。";
    }
    catch
    {
        await tx.RollbackAsync();
        throw; // 事务失败保留脏状态，用户可重试或点击“放弃修改”
    }
}

// 放弃全部未保存修改（一键还原单元格值 + 回滚新增/删除行，同时兼容 ColumnarSheetTable<T>）
public void DiscardAll() => SheetOps.RejectChanges();
```

### 12.2 全通道单元格变更事件（`CellValueChanged`）

如果需要在每次值变更后立即联动计算其他字段或写审计日志，直接订阅 `CellValueChanged`：

```csharp
Sheet.CellValueChanged += (_, e) =>
{
    // e.Source 精确区分来源：Edit / Paste / Fill / Clear / Widget / Programmatic / Undo / Redo / Reject
    // e.BindingPath / e.RowIndex / e.RowItem / e.OldValue / e.NewValue
};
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

截图来自 v3.1.23 的耐力测试。[查看详细报告与其余截图](docs/endurance-72h-report/72h-endurance-report.md)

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
