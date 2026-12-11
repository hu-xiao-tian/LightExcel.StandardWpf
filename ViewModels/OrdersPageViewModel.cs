using System.Collections;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Windows.Input;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using System.Windows;
using LightExcel.Models;
using LightExcel.Controls;
using LightExcel.DataExchange;
using LightExcel.StandardWpf.Models;
using LightExcel.StandardWpf.Services;

namespace LightExcel.StandardWpf.ViewModels;

/// <summary>
/// “订单表格”页面的 ViewModel。
/// 负责加载 SQLite 订单、导入导出、选中行读取与汇总行计算。
///
/// 用 CommunityToolkit.Mvvm 的两个基类，不用源生成器：
///   ObservableObject                  → SetProperty / OnPropertyChanged
///   AsyncRelayCommand / RelayCommand  → 现成的 ICommand 实现
///
/// 约定：属性 setter 只做一件事——SetProperty；派生通知和命令刷新放在赋值处。
/// </summary>
public sealed class OrdersPageViewModel : ObservableObject, IDisposable
{
    /// <summary>
    /// v3.2.3+ 统一表格运行期数据操作中枢（与标准 ItemsSource、Columns 职责正交）：
    /// 一处收拢汇总（SetSummary）、强类型流式合并（Merge）、变更追踪写库（TrackChanges/GetChanges/AcceptChanges/RejectChanges）与零控件导入导出（ExportViewAsync/ExportSourceAsync/ImportAsync）。
    /// </summary>
    public SheetController<CorrugatedOrder> OrderController { get; } =new SheetController<CorrugatedOrder> { TrackChanges = true }.SetSummary(CalculateOrdersSummary);

    private static OrderSummary? CalculateOrdersSummary(SheetViewContext view, CancellationToken token)
    {
        int count = view.RowCount;
        if (count == 0) return null;

        double? avgLayers    = view.Average(nameof(CorrugatedOrder.Layers), token);
        double? avgBoxL      = view.Average(nameof(CorrugatedOrder.BoxL), token);
        double? avgBoxW      = view.Average(nameof(CorrugatedOrder.BoxW), token);
        double? avgBoxH      = view.Average(nameof(CorrugatedOrder.BoxH), token);
        double? avgThickness = view.Average(nameof(CorrugatedOrder.BoardThickness), token);
        long developLength  = view.SumInt64(nameof(CorrugatedOrder.DevelopL), token);
        long developWidth   = view.SumInt64(nameof(CorrugatedOrder.DevelopW), token);
        int completed       = view.CountWhere(nameof(CorrugatedOrder.OrderStatus), "已完成", token);
        int urgent          = view.CountWhere(nameof(CorrugatedOrder.Priority), "加急", token);
        DateTime? firstDate = view.MinDateTime(nameof(CorrugatedOrder.OrderDate), token);
        DateTime? lastDate  = view.MaxDateTime(nameof(CorrugatedOrder.DeliveryDate), token);

        // 赋给哪个字段，结果就显示在哪一列下面。
        return new OrderSummary
        {
            OrderNo        = $"共 {count:N0} 单",
            OrderDate      = firstDate is { } first && first != default ? $"最早 {first:yyyy-MM-dd}" : null,
            DeliveryDate   = lastDate is { } last && last != default ? $"最晚 {last:yyyy-MM-dd}" : null,
            OrderStatus    = $"已完成 {completed:N0} 条",
            Priority       = $"加急 {urgent:N0} 条",
            Layers         = $"平均 {avgLayers:N2}",
            BoxL           = $"平均 {avgBoxL:N2}",
            BoxW           = $"平均 {avgBoxW:N2}",
            BoxH           = $"平均 {avgBoxH:N2}",
            BoardThickness = $"平均 {avgThickness:N2}",
            DevelopL       = $"合计 {developLength:N0}",
            DevelopW       = $"合计 {developWidth:N0}"
        };
    }

    private readonly OrderRepository _repository;
    private readonly CancellationTokenSource _lifetime = new();

    // 命令的具体实现留在私有字段里，对外只暴露 ICommand
    private readonly AsyncRelayCommand _loadCommand;
    private readonly RelayCommand _addOrderCommand;
    private readonly RelayCommand<IList?> _deleteSelectedCommand;
    private readonly RelayCommand _clearCommand;
    private readonly AsyncRelayCommand _saveChangesCommand;
    private readonly RelayCommand _discardChangesCommand;
    private readonly AsyncRelayCommand _importCommand;
    private readonly AsyncRelayCommand _exportCommand;
    private readonly AsyncRelayCommand _exportMergedCommand;
    private readonly AsyncRelayCommand _exportSourceCommand;

    public ICommand AddOrderCommand => _addOrderCommand;
    public ICommand DeleteSelectedCommand => _deleteSelectedCommand;
    public ICommand SaveChangesCommand => _saveChangesCommand;
    public ICommand DiscardChangesCommand => _discardChangesCommand;
    public ICommand ImportCommand => _importCommand;
    public ICommand ExportCommand => _exportCommand;
    public ICommand ExportMergedCommand => _exportMergedCommand;
    public ICommand ExportSourceCommand => _exportSourceCommand;

    private IList? _selectedOrders;

    /// <summary>选中行的完整数据，只读实时集合；业务命令中可用 SelectedOrders?.Cast<CorrugatedOrder>().ToList() 取得当前选中订单。</summary>
    public IList? SelectedOrders
    {
        get => _selectedOrders;
        set => SetProperty(ref _selectedOrders, value);
    }

    private readonly RelayCommand _readSelectedOrdersCommand;
    private readonly RelayCommand _applyComputedMergeCommand;
    private readonly RelayCommand _applyGridMergeCommand;
    private readonly RelayCommand _clearMergeRulesCommand;
    private readonly RelayCommand<SheetColumn?> _renameColumnCommand;
    private readonly RelayCommand<object?> _previewReceiptCommand;
    private readonly RelayCommand<object?> _printReceiptCommand;
    private readonly RelayCommand<object?> _handPrintReceiptCommand;
    private readonly RelayCommand<IList?> _batchPrintReceiptCommand;

    public ICommand ReadSelectedOrdersCommand => _readSelectedOrdersCommand;
    public ICommand ApplyComputedMergeCommand => _applyComputedMergeCommand;
    public ICommand ApplyGridMergeCommand => _applyGridMergeCommand;
    public ICommand ClearMergeRulesCommand => _clearMergeRulesCommand;
    public ICommand RenameColumn => _renameColumnCommand;
    public ICommand PreviewReceipt => _previewReceiptCommand;
    public ICommand PrintReceipt => _printReceiptCommand;
    public ICommand HandPrintReceipt => _handPrintReceiptCommand;
    public ICommand BatchPrintReceipt => _batchPrintReceiptCommand;

    private void ApplyComputedMerge()
    {
        if (SourceOrders is not { Count: > 0 })
        {
            Status = "请先加载数据库订单后再演示代码合并。";
            return;
        }
        OrderController.Merge(m => m
            // 1. 按同「优先级」相邻合并：全程 o => o.字段 强类型智能提示，同时展示原值合并、自定义单数统计与展开长/宽实时求和
            .WhenSame(o => o.Priority, g => g
                .Merge(o => o.Priority)
                .Merge(o => o.OrderStatus).Compute(rows => $"同优先级 {rows.Count} 单")
                .Merge(o => o.DevelopL).Sum(format: "合计 #,##0")
                .Merge(o => o.DevelopW).Sum(format: "合计 #,##0"))
            // 2. 按同「瓦楞层数」相邻合并：展示箱长均值（Average）
            .WhenSame(o => o.Layers, g => g
                .Merge(o => o.Layers)
                .Merge(o => o.BoxL).Average(format: "均 #0")));
        Status = "已应用 MVVM 流式合并：同优先级自动合并并求和展开长/宽（Sum）+ 统计单数（Compute），同瓦楞层数自动求箱长均值（Average）。";
    }

    private void ApplyGridMerge()
    {
        if (SourceOrders is not { Count: > 0 })
        {
            Status = "请先加载数据库订单后再演示二维 Grid 合并。";
            return;
        }
        OrderController.Merge(m => m
            // 演示跨多行 × 多列的定点大块合并（高优占坑，全程强类型属性表达式智能提示）
            .Merge(startRow: 0, rowCount: 3, o => o.CustCode, o => o.CustName)
            .Merge(startRow: 4, rowCount: 2, o => o.Product, o => o.BoxType)
            // 演示左右两屏连续同值二维矩形 Grid 合并（自动避让高优块、杜绝梯形/L 形）
            .Grid(o => o.Salesman, o => o.OrderStatus, o => o.Plant, o => o.Priority)
                .Direction(SheetMergeDirection.HorizontalFirst)
            .Grid(o => o.BoxType, o => o.Layers, o => o.Flute)
                .Direction(SheetMergeDirection.HorizontalFirst));
        Status = "已应用 MVVM 二维 Grid 合并：前几行展示跨列大块合并，业务员/状态/厂区/优先级与箱型/层数/楞型自动执行无梯形矩形合并。";
    }

    private void ClearMergeRules()
    {
        OrderController.ClearMerges();
        Status = "已清除合并规则。";
    }

    private string _selectedOrdersPreview = "Ctrl＋单击选中几行，再点击“读取选中行数据”查看。";
    public string SelectedOrdersPreview
    {
        get => _selectedOrdersPreview;
        private set => SetProperty(ref _selectedOrdersPreview, value);
    }

    // 按钮命令在 UI 线程执行。这里只读取选中项，不操作窗口或控件。
    private void ReadSelectedOrders()
    {
        // 这一行就是获取全部选中行：每一项都是完整的原始订单对象。
        List<CorrugatedOrder> orders = SelectedOrders?.Cast<CorrugatedOrder>().ToList() ?? [];

        if (orders.Count == 0)
        {
            SelectedOrdersPreview = "没有选中订单，请先选择一行或用 Ctrl 选择多行。";
            return;
        }

        // 在这里使用 orders 做业务处理；所有 100 个字段都可以读取。
        // 例如：orders[0].OrderNo、orders[0].CustName、orders[0].BoxL。
        // 下方只是展示前 5 条，避免把大量文本一次塞进界面；orders 包含全部选中行。
        SelectedOrdersPreview = $"上次读取：共 {orders.Count:N0} 条，以下预览前 {Math.Min(orders.Count, 5)} 条：\n"
            + string.Join("\n", orders.Take(5).Select(order =>
                $"订单号：{order.OrderNo}　客户：{order.CustName}　状态：{order.OrderStatus}　箱长：{order.BoxL} mm"));
    }

    private CorrugatedOrder? _selectedOrder;
    private int _selectedOrderIndex = 0;

    /// <summary>当前选中行的完整订单；未选中时为空。</summary>
    public CorrugatedOrder? SelectedOrder
    {
        get => _selectedOrder;
        set => SetProperty(ref _selectedOrder, value);
    }

    /// <summary>当前排序、筛选结果中的行索引，从 0 开始；未选中时为 -1。</summary>
    public int SelectedOrderIndex
    {
        get => _selectedOrderIndex;
        set => SetProperty(ref _selectedOrderIndex, value);
    }

    private async Task ImportAsync()
    {
        IsLoading = true;
        try
        {
            if (await OrderController.ImportAsync(importedOrders => SourceOrders = importedOrders, cancellationToken: _lifetime.Token))
                Status = $"已导入 {SourceOrders?.Count ?? 0:N0} 条源数据。";
        }
        catch (OperationCanceledException) when (_lifetime.IsCancellationRequested) { }
        catch (Exception ex) { Status = "导入失败：" + ex.Message; }
        finally { IsLoading = false; }
    }

    private XlsxStyleMode _exportStyleMode = XlsxStyleMode.LightPrint;

    /// <summary>XLSX 导出样式模式：LightPrint（浅色打印友好+条件色，默认）、MatchView（1:1 还原深/浅色页面）或 None（极速纯数据）。</summary>
    public XlsxStyleMode ExportStyleMode
    {
        get => _exportStyleMode;
        set => SetProperty(ref _exportStyleMode, value);
    }

    private Task ExportViewAsync(bool includeMerges)
    {
        if (!CanClear()) return Task.CompletedTask;

        return ExportFileAsync(token =>
        {
            var options = new FileExportOptions
            {
                StyleMode = ExportStyleMode,
                CellMergeMode = includeMerges ? CellMergeExportMode.CurrentView : CellMergeExportMode.Flat
            };
            return OrderController.ExportViewAsync(options, token);
        }, includeMerges ? "当前合并视图已导出。" : "当前视图已导出。");
    }

    private Task ExportSourceAsync()
    {
        if (SourceOrders is null || IsLoading) return Task.CompletedTask;

        return ExportFileAsync(
            token => OrderController.ExportSourceAsync(new FileExportOptions { StyleMode = ExportStyleMode }, token),
            "全部源数据已导出。");
    }

    private async Task ExportFileAsync(Func<CancellationToken, Task<bool>> export, string successMessage)
    {
        IsLoading = true;
        try
        {
            if (await export(_lifetime.Token))
                Status = successMessage;
        }
        catch (OperationCanceledException) when (_lifetime.IsCancellationRequested) { }
        catch (Exception ex) { Status = "导出失败：" + ex.Message; }
        finally { IsLoading = false; }
    }

    /// <summary>20 列精简版统一列定义（单级列 + 三级分组表头统一用 Columns），第一个导航页默认用它。</summary>
    private static readonly SheetColumnCollection CompactColumns = BuildCompactColumns();

    private static SheetColumnCollection BuildCompactColumns()
    {
        var layersCol = new SheetColumn
        {
            BindingPath = nameof(CorrugatedOrder.Layers),
            Header = "瓦楞层数",
            HorizontalContentAlignment = HorizontalAlignment.Center
        };
        // 方式 2（后台列定义链式写法）：按值设置前景色/背景色，未命中自动继承 RowStyle
        layersCol.WhenValue(7, "#4ADE80", "#2622C55E")
                 .WhenValue(3, "#FF6B81", "#26FF4D6D");

        return new SheetColumnCollection()
            .Add(new SheetColumn
            {
                BindingPath = nameof(CorrugatedOrder.OrderNo),
                Header = "订单号",
                Width = 150,
                IsReadOnly = true,
                IsRowKey = true,
                HorizontalContentAlignment = HorizontalAlignment.Center,
                VerticalContentAlignment = VerticalAlignment.Center,
                HeaderHorizontalContentAlignment = HorizontalAlignment.Center,
                HeaderVerticalContentAlignment = VerticalAlignment.Center
            })
            .Add(new SheetColumn
            {
                BindingPath = nameof(CorrugatedOrder.OrderDate),
                Header = "订单日期",
                MergePolicy = SheetMergePolicy.SameValue,
                Width = 120,
                MinWidth = 108,
                StringFormat = "{0:yyyy-MM-dd}"
            })
            .AddGroup("订单信息", g => g
                .AddGroup("客户资料", sub => sub
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.CustCode), Header = "客户编码" })
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.CustName), Header = "客户名称", Width = 160, MinWidth = 156, MergePolicy = SheetMergePolicy.SameValue, IsReadOnly = true })
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Industry), Header = "客户行业" }))
                .AddGroup("订单执行", sub => sub
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.DeliveryDate), Header = "交货日期", Width = 120, MinWidth = 108, StringFormat = "{0:yyyy-MM-dd}" })
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.OrderStatus), Header = "订单状态", MinWidth = 112 })
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Salesman), Header = "业务员" })
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Plant), Header = "生产厂区" })
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Priority), Header = "优先级", MinWidth = 112 })))
            .AddGroup("产品信息", g => g
                .AddGroup("箱型规格", sub => sub
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Product), Header = "产品名称", Width = 160 })
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.BoxType), Header = "箱型代码" })
                    .Add(layersCol)
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Flute), Header = "楞型" }))
                .AddGroup("成箱尺寸", sub => sub
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.BoxL), Header = "箱长(mm)" })
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.BoxW), Header = "箱宽(mm)" })
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.BoxH), Header = "箱高(mm)" }))
                .AddGroup("纸板展开", sub => sub
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.BoardThickness), Header = "纸板厚度(mm)", StringFormat = "{0:0.##}" })
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.DevelopL), Header = "展开长(mm)", MinWidth = 144 })
                    .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.DevelopW), Header = "展开宽(mm)", MinWidth = 144 })));
    }

    /// <summary>绑定到表格 Columns 的统一列与三级表头定义。100 列页面由构造函数注入另一套。</summary>
    public SheetColumnCollection OrderColumns { get; }

    private readonly string _rangeHint;

    private ObservableCollection<CorrugatedOrder>? _sourceOrders;
    private SheetViewItems? _viewOrders;
    private string _status = "点击“加载数据库订单”读取数据。";
    private bool _isLoading;
    private double _loadMilliseconds;

    /// <param name="repository">数据源。</param>
    /// <param name="columns">统一列与表头定义；不传则用 20 列精简版。</param>
    /// <param name="rangeHint">加载提示里显示的范围说明。</param>
    public OrdersPageViewModel(
        OrderRepository repository,
        SheetColumnCollection? columns = null,
        string rangeHint = "20 列 · 最多 100 万行")
    {
        _repository = repository;
        _rangeHint = rangeHint;
        OrderColumns = columns ?? CompactColumns;
        _loadCommand = new AsyncRelayCommand(LoadAsync, CanLoad);
        _addOrderCommand = new RelayCommand(AddOrder, CanClear);
        _deleteSelectedCommand = new RelayCommand<IList?>(DeleteSelected, _ => CanClear());
        _clearCommand = new RelayCommand(Clear, CanClear);
        _saveChangesCommand = new AsyncRelayCommand(SaveChangesAsync, CanSaveOrDiscard);
        _discardChangesCommand = new RelayCommand(DiscardChanges, CanSaveOrDiscard);
        _importCommand = new AsyncRelayCommand(ImportAsync, CanLoad);
        OrderController.ChangesChanged += (_, _) =>
        {
            _saveChangesCommand.NotifyCanExecuteChanged();
            _discardChangesCommand.NotifyCanExecuteChanged();
        };
        _exportCommand = new AsyncRelayCommand(() => ExportViewAsync(false), CanClear);
        _exportMergedCommand = new AsyncRelayCommand(() => ExportViewAsync(true), CanClear);
        _exportSourceCommand = new AsyncRelayCommand(ExportSourceAsync, CanClear);
        _readSelectedOrdersCommand = new RelayCommand(ReadSelectedOrders);
        _applyComputedMergeCommand = new RelayCommand(ApplyComputedMerge);
        _applyGridMergeCommand = new RelayCommand(ApplyGridMerge);
        _clearMergeRulesCommand = new RelayCommand(ClearMergeRules);
        _renameColumnCommand = new RelayCommand<SheetColumn?>(col =>
        {
            if (col is null) return;
            SelectedOrdersPreview = $"[列头右键菜单] 触发「重命名列」→ 标题：{col.Header}，字段：{col.BindingPath}（当前宽：{col.Width}）";
            Status = $"右键列头：{col.Header}";
        });
        _previewReceiptCommand = new RelayCommand<object?>(item => HandleRowMenuAction("预览标签", item));
        _printReceiptCommand = new RelayCommand<object?>(item => HandleRowMenuAction("打印标签", item));
        _handPrintReceiptCommand = new RelayCommand<object?>(item => HandleRowMenuAction("手动打印", item));
        _batchPrintReceiptCommand = new RelayCommand<IList?>(HandleBatchRowMenuAction);
    }

    private void HandleBatchRowMenuAction(IList? items)
    {
        var orders = items?.OfType<CorrugatedOrder>().ToList() ?? [];
        if (orders.Count == 0)
        {
            SelectedOrdersPreview = "[行右键菜单 · {sheet:SelectedRows}] 未选中任何订单行。";
            return;
        }
        SelectedOrdersPreview = $"[行右键菜单 · {{sheet:SelectedRows}}] 批量打印已选中 {orders.Count:N0} 条订单（首单：{orders[0].OrderNo}，末单：{orders[^1].OrderNo}）";
        Status = $"已触发批量打印：共 {orders.Count:N0} 单";
    }

    private void HandleRowMenuAction(string actionName, object? item)
    {
        var order = item as CorrugatedOrder ?? SelectedOrder;
        if (order is null)
        {
            SelectedOrdersPreview = $"[行右键菜单] 触发「{actionName}」，未命中有效订单行。";
            return;
        }
        SelectedOrdersPreview = $"[行右键菜单] 触发「{actionName}」→ 订单号：{order.OrderNo}　客户：{order.CustName}　状态：{order.OrderStatus}　厂区：{order.Plant}";
        Status = $"已执行「{actionName}」：{order.OrderNo}";
    }

    /// <summary>查询或导入得到的完整订单集合。表格从这里生成筛选后的视图。</summary>
    public ObservableCollection<CorrugatedOrder>? SourceOrders
    {
        get => _sourceOrders;
        set
        {
            if (ReferenceEquals(_sourceOrders, value)) return;
            if (SetProperty(ref _sourceOrders, value))
            {
                _addOrderCommand.NotifyCanExecuteChanged();
                _deleteSelectedCommand.NotifyCanExecuteChanged();
                _clearCommand.NotifyCanExecuteChanged();
                _exportCommand.NotifyCanExecuteChanged();
                _exportMergedCommand.NotifyCanExecuteChanged();
                _exportSourceCommand.NotifyCanExecuteChanged();
            }
        }
    }

    /// <summary>表格输出的实时视图，按当前筛选和排序读取。集合只能在 UI 线程访问。</summary>
    public SheetViewItems? ViewOrders
    {
        get => _viewOrders;
        set => SetProperty(ref _viewOrders, value);
    }

    public string Status
    {
        get => _status;
        private set => SetProperty(ref _status, value);
    }


    public bool IsLoading
    {
        get => _isLoading;
        private set
        {
            if (!SetProperty(ref _isLoading, value)) return;

            _loadCommand.NotifyCanExecuteChanged();
            _addOrderCommand.NotifyCanExecuteChanged();
            _deleteSelectedCommand.NotifyCanExecuteChanged();
            _clearCommand.NotifyCanExecuteChanged();
            _saveChangesCommand.NotifyCanExecuteChanged();
            _discardChangesCommand.NotifyCanExecuteChanged();
            _importCommand.NotifyCanExecuteChanged();
            _exportCommand.NotifyCanExecuteChanged();
            _exportMergedCommand.NotifyCanExecuteChanged();
            _exportSourceCommand.NotifyCanExecuteChanged();
        }
    }

    public double LoadMilliseconds
    {
        get => _loadMilliseconds;
        private set => SetProperty(ref _loadMilliseconds, value);
    }

    public int TotalRows => _repository.Count;




    /// <summary>加载命令。对外只声明标准 ICommand，具体实现是 AsyncRelayCommand。</summary>
    public ICommand LoadCommand => _loadCommand;

    /// <summary>清空命令。</summary>
    public ICommand ClearCommand => _clearCommand;

    private async Task LoadAsync()
    {
        if (IsLoading) return;

        IsLoading = true;
    
        Status = $"正在从 SQLite 加载订单（{_rangeHint}）…";

        try
        {
           
            var orders = await _repository.LoadAllAsync(_lifetime.Token);
            _lifetime.Token.ThrowIfCancellationRequested();
          

            // 不会逐条触发 CollectionChanged，10 万行也不会有 10 万次通知
            SourceOrders = new ObservableCollection<CorrugatedOrder>(orders);
            Status = $"已加载 {orders.Count:N0} 条订单。";

   
        }
        catch (OperationCanceledException) when (_lifetime.IsCancellationRequested) { }
        catch (Exception ex)
        {
            Status = "加载失败：" + ex.Message;
        }
        finally
        {
            IsLoading = false;
            
        }
    }

    private void Clear()
    {
        SourceOrders = null;
        Status = "已清空表格。";

     
    }

    private bool CanLoad() => !IsLoading;

    private bool CanClear() => SourceOrders is not null && !IsLoading;

    private bool CanSaveOrDiscard() => !IsLoading && OrderController.HasChanges;

    private void AddOrder()
    {
        if (SourceOrders is null || IsLoading) return;

        var today = DateTime.Today;
        var newOrder = new CorrugatedOrder
        {
            OrderNo = $"NEW{DateTime.Now:yyyyMMddHHmmssfff}",
            OrderDate = today,
            CustCode = "C-9999",
            CustName = "新增测试客户",
            Industry = "电子制造",
            DeliveryDate = today.AddDays(7),
            OrderStatus = "待排产",
            Salesman = "李婷",
            Plant = "杭州厂",
            Priority = "加急",
            Product = "新增瓦楞纸箱",
            BoxType = "0201",
            Layers = 5,
            Flute = "BC",
            BoxL = 400,
            BoxW = 300,
            BoxH = 250,
            BoardThickness = 6.8,
            DevelopL = 1440,
            DevelopW = 560
        };

        // 插入顶部便于立刻看到与继续编辑；OrderController 自动计入 Added
        SourceOrders.Insert(0, newOrder);
        SelectedOrder = newOrder;
        Status = $"已新增订单 {newOrder.OrderNo}（未保存，点击「保存写库」执行 SQLite INSERT，或「放弃修改」撤销新增）。";
    }

    private void DeleteSelected(IList? paramItems)
    {
        if (SourceOrders is null || IsLoading) return;

        var targets = (paramItems ?? SelectedOrders)?.OfType<CorrugatedOrder>().ToList() ?? [];
        if (targets.Count == 0 && SelectedOrder is { } current)
            targets.Add(current);

        if (targets.Count == 0)
        {
            Status = "请先选中要删除的订单行（支持 Ctrl / Shift 多选）。";
            return;
        }

        foreach (var item in targets)
            SourceOrders.Remove(item);

        Status = $"已在内存中删除 {targets.Count:N0} 条订单（未保存，点击「保存写库」执行 SQLite DELETE，或「放弃修改」一键恢复）。";
    }

    private async Task SaveChangesAsync()
    {
        var diff = OrderController.GetChanges();
        if (!diff.HasChanges) return;

        IsLoading = true;
        try
        {
            int affected = await _repository.SaveChangesAsync(diff, _lifetime.Token);
            OrderController.AcceptChanges();
            Status = $"增量写回 SQLite 成功：新增 {diff.Added.Count} 行、修改 {diff.Modified.Count} 行、删除 {diff.Deleted.Count} 行（共影响 {affected} 条记录）。";
        }
        catch (OperationCanceledException) when (_lifetime.IsCancellationRequested) { }
        catch (Exception ex)
        {
            Status = "写回数据库失败：" + ex.Message;
        }
        finally
        {
            IsLoading = false;
        }
    }

    private void DiscardChanges()
    {
        OrderController.RejectChanges();
        Status = "已放弃全部未保存变更（修改格已还原、未保存新增行已移除、已删行已恢复）。";
    }

    public void Dispose() => _lifetime.Cancel();
}
