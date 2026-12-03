using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Input;
using System.Windows.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using LightExcel.Controls;
using LightExcel.DataExchange;
using LightExcel.Models;
using LightExcel.StandardWpf.Models;
using LightExcel.StandardWpf.Services;
using Microsoft.Win32;

namespace LightExcel.StandardWpf.ViewModels;

/// <summary>
/// “列式纯内存 · 真实数据库”演示页 ViewModel（纯 MVVM）。
/// 直接从真实 SQLite 数据库（corrugated-2m.db / corrugated.db）并行读取到
/// <see cref="ColumnarSheetTable"/>，零 POCO 对象，全自动紧缩编码与统一计算 API。
/// </summary>
public sealed class ColumnarMemoryPageViewModel : ObservableObject, IDisposable
{
    public sealed record DbOption(string Label, string FullPath, long TotalRows, double SizeMb)
    {
        public override string ToString() => Label;
    }

    public sealed record RowLimitOption(string Label, int MaxRows)
    {
        public override string ToString() => Label;
    }

    public sealed record ColumnCountOption(string Label, int ColumnCount)
    {
        public override string ToString() => Label;
    }

    public sealed record LoadModeOption(string Label, ColumnarOrderRepository.ColumnarLoadMode Mode)
    {
        public override string ToString() => Label;
    }

    private readonly DispatcherTimer _metricsTimer;
    private CancellationTokenSource? _loadCts;

    private DbOption? _selectedDb;
    private RowLimitOption _selectedRowLimit;
    private ColumnCountOption _selectedColumnCount;
    private LoadModeOption _selectedLoadMode;
    private ColumnarSheetTable? _columnarTable;
    private IReadOnlyList<SheetHeader>? _tableHeaders;
    private bool _isBusy;
    private bool _isReadOnly = true;
    private bool _isLightTheme;
    private string _status = "选择本地真实 SQLite 数据库与行列范围，点击「从 SQLite 加载」直读到 ColumnarSheetTable。";
    private string _dbSummaryText = "-";
    private string _rowCountText = "0 行";
    private string _loadTimeText = "-";
    private string _managedHeapText = "-";
    private string _privateMemText = "-";
    private string _pocoCompareText = "-";

    public ObservableCollection<DbOption> DatabaseOptions { get; } = [];

    public IReadOnlyList<RowLimitOption> RowLimitOptions { get; } =
    [
        new("10 万行", 100_000),
        new("50 万行", 500_000),
        new("100 万行", 1_000_000),
        new("200 万行（全库）", 2_000_000)
    ];

    public IReadOnlyList<ColumnCountOption> ColumnCountOptions { get; } =
    [
        new("20 列（核心订单）", 20),
        new("100 列（全字段）", 100)
    ];

    public IReadOnlyList<LoadModeOption> LoadModeOptions { get; } =
    [
        new("模型模板直读 Load<CorrugatedOrder>", ColumnarOrderRepository.ColumnarLoadMode.TypedSchemaReader),
        new("无实体直读 Load(reader)", ColumnarOrderRepository.ColumnarLoadMode.SchemalessReader),
        new("实体集合转列式 From(List<CorrugatedOrder>)", ColumnarOrderRepository.ColumnarLoadMode.EntityListToColumnar)
    ];

    public DbOption? SelectedDb
    {
        get => _selectedDb;
        set
        {
            if (SetProperty(ref _selectedDb, value))
            {
                DbSummaryText = value is null
                    ? "未选择数据库"
                    : $"{Path.GetFileName(value.FullPath)} ({value.SizeMb:F0} MB · {value.TotalRows:N0} 行)";
                _loadCommand.NotifyCanExecuteChanged();
            }
        }
    }

    public RowLimitOption SelectedRowLimit
    {
        get => _selectedRowLimit;
        set => SetProperty(ref _selectedRowLimit, value);
    }

    public ColumnCountOption SelectedColumnCount
    {
        get => _selectedColumnCount;
        set => SetProperty(ref _selectedColumnCount, value);
    }

    public LoadModeOption SelectedLoadMode
    {
        get => _selectedLoadMode;
        set => SetProperty(ref _selectedLoadMode, value);
    }

    public ColumnarSheetTable? ColumnarTable
    {
        get => _columnarTable;
        private set
        {
            if (SetProperty(ref _columnarTable, value))
            {
                _clearCommand.NotifyCanExecuteChanged();
                _exportCommand.NotifyCanExecuteChanged();
            }
        }
    }

    public IReadOnlyList<SheetHeader>? TableHeaders
    {
        get => _tableHeaders;
        private set => SetProperty(ref _tableHeaders, value);
    }

    public bool IsBusy
    {
        get => _isBusy;
        private set
        {
            if (SetProperty(ref _isBusy, value))
            {
                _loadCommand.NotifyCanExecuteChanged();
                _cancelCommand.NotifyCanExecuteChanged();
                _browseDbCommand.NotifyCanExecuteChanged();
                _clearCommand.NotifyCanExecuteChanged();
                _exportCommand.NotifyCanExecuteChanged();
            }
        }
    }

    public bool IsReadOnly { get => _isReadOnly; set => SetProperty(ref _isReadOnly, value); }

    public bool IsLightTheme
    {
        get => _isLightTheme;
        set
        {
            if (SetProperty(ref _isLightTheme, value))
                OnPropertyChanged(nameof(Theme));
        }
    }

    public SpreadsheetTheme Theme => _isLightTheme ? SpreadsheetTheme.Light : SpreadsheetTheme.Dark;

    public string Status { get => _status; private set => SetProperty(ref _status, value); }
    public string DbSummaryText { get => _dbSummaryText; private set => SetProperty(ref _dbSummaryText, value); }
    public string RowCountText { get => _rowCountText; private set => SetProperty(ref _rowCountText, value); }
    public string LoadTimeText { get => _loadTimeText; private set => SetProperty(ref _loadTimeText, value); }
    public string ManagedHeapText { get => _managedHeapText; private set => SetProperty(ref _managedHeapText, value); }
    public string PrivateMemText { get => _privateMemText; private set => SetProperty(ref _privateMemText, value); }
    public string PocoCompareText { get => _pocoCompareText; private set => SetProperty(ref _pocoCompareText, value); }

    private readonly AsyncRelayCommand _loadCommand;
    private readonly RelayCommand _cancelCommand;
    private readonly RelayCommand _browseDbCommand;
    private readonly RelayCommand _clearCommand;
    private readonly AsyncRelayCommand<SpreadsheetVisual?> _exportCommand;

    public ICommand LoadCommand => _loadCommand;
    public ICommand CancelCommand => _cancelCommand;
    public ICommand BrowseDbCommand => _browseDbCommand;
    public ICommand ClearCommand => _clearCommand;
    public ICommand ExportCommand => _exportCommand;

    public ColumnarMemoryPageViewModel(IEnumerable<string> initialDbPaths)
    {
        _selectedColumnCount = ColumnCountOptions[0]; // 默认 20 列
        _selectedRowLimit = RowLimitOptions[3];       // 默认 200 万行（全库）
        _selectedLoadMode = LoadModeOptions[0];       // 默认有实体模板直读 Load<CorrugatedOrder>

        _loadCommand = new AsyncRelayCommand(LoadFromSqliteAsync, () => !IsBusy && SelectedDb is not null);
        _cancelCommand = new RelayCommand(CancelLoad, () => IsBusy);
        _browseDbCommand = new RelayCommand(BrowseDatabase, () => !IsBusy);
        _clearCommand = new RelayCommand(Clear, () => !IsBusy && ColumnarTable is not null);
        _exportCommand = new AsyncRelayCommand<SpreadsheetVisual?>(ExportAsync, _ => !IsBusy && ColumnarTable is not null);

        foreach (string path in initialDbPaths.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (File.Exists(path)) TryAddDatabaseOption(path, select: false);
        }

        SelectedDb = DatabaseOptions.OrderByDescending(d => d.TotalRows).FirstOrDefault();
        if (SelectedDb is { TotalRows: <= 100_000 })
            SelectedRowLimit = RowLimitOptions[0];

        _metricsTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(1500) };
        _metricsTimer.Tick += (_, _) => RefreshMemoryMetrics();
        _metricsTimer.Start();
        RefreshMemoryMetrics();
    }

    private async Task LoadFromSqliteAsync()
    {
        if (IsBusy || SelectedDb is null) return;

        _loadCts?.Cancel();
        _loadCts?.Dispose();
        _loadCts = new CancellationTokenSource();
        var token = _loadCts.Token;

        string dbPath = SelectedDb.FullPath;
        int colCount = SelectedColumnCount.ColumnCount;
        int maxRows = SelectedRowLimit.MaxRows;
        var loadMode = SelectedLoadMode.Mode;

        IsBusy = true;
        Status = $"正在以【{SelectedLoadMode.Label}】读取 {Path.GetFileName(dbPath)}（{Math.Min(SelectedDb.TotalRows, maxRows):N0} 行 × {colCount} 列）…";

        try
        {
            // ① 清空旧表并准备内存统计基线（仅用于页面对比条）
            long heapBefore = await PrepareMemoryBaselineAsync(token);
            var progress = CreateProgressReporter(dbPath, token);

            // ② 从真实 SQLite 加载进 ColumnarSheetTable（支持三种方式切换对比）：
            //    - TypedSchemaReader   : Load<CorrugatedOrder>(reader) —— 借用实体属性名与类型，零 POCO 实例
            //    - SchemalessReader    : Load(reader)                  —— 完全无实体类，直接按 SQL 列名建表
            //    - EntityListToColumnar: OrderRepository → List<CorrugatedOrder> → ColumnarSheetTable.From(orders)
            var result = await ColumnarOrderRepository.LoadColumnarAsync(dbPath, colCount, maxRows, loadMode, progress, token);
            token.ThrowIfCancellationRequested();

            // ③ 业务计算区（纯 LINQ 阅读习惯，零堆分配、不猜列类型）：
            // --- 示例 A：有实体类（Load<CorrugatedOrder> / From(List<CorrugatedOrder>) 直接返回强类型 ColumnarSheetTable<CorrugatedOrder>）---
            // 零 POCO 分配、列号静态固化，200 万行单列改 ~1–3 ms、聚合 ~8 ms；取消注释即可直接体验：
            if (result.Table is ColumnarSheetTable<CorrugatedOrder> orders)
            {
                orders.Set(x => x.BoardThickness, v => v * 1.13);
                orders.Where(x => x.Flute == "BC").Set(x => x.Flute, "特强BC");
                orders.Where(x => x.Priority == "加急" && x.Layers == 7)
                      .Set(x => x.BoxW, v => v + 50)
                      .Set(x => x.OrderStatus, "加急处理中");
                orders.Set("CalcArea", "计算面积", x => x.BoxL * x.BoxW / 1e6);
                int deleted = orders.Where(x => x.OrderStatus == "已完成").Delete();
                long sumW = orders.Where(x => x.Priority == "加急").Sum(x => x.BoxW);
                int distinctN = orders.DistinctCount(x => x.OrderNo);
            }
            else
            {
                // --- 示例 B：无实体类（Load(reader) 返回 ColumnarSheetTable），直接按 SQL 原始字段名操作 ---
                var rawTable = result.Table;
                 rawTable.Set("board_thickness", r => r["board_thickness"] * 1.13);
                 rawTable.Where(r => r["flute"] == "BC").Set("flute", "特强BC");
                 rawTable.Set("calc_area", "计算面积", r => r["box_l"] * r["box_w"] / 1e6);
                 double sumRaw = rawTable.Where(r => r["priority"] == "加急").Sum(r => r["box_w"]);
            }

            // ④ 绑定到表格并更新监控指标
            //    无实体直读模式直接 TableHeaders = null（由 SpreadsheetVisual 按 SQL 列名自动生成列，完全零模板）
            TableHeaders = loadMode == ColumnarOrderRepository.ColumnarLoadMode.SchemalessReader
                ? null
                : (colCount == 100 ? FullOrderHeaders.Create() : Create20ColumnHeaders());
            ColumnarTable = result.Table;
            await UpdateLoadMetricsAsync(result, dbPath, heapBefore, token);
        }
        catch (OperationCanceledException)
        {
            Status = "已取消数据库加载。";
        }
        catch (Exception ex)
        {
            Status = $"加载失败：{ex.Message}";
        }
        finally
        {
            IsBusy = false;
        }
    }

    private DbOption? TryAddDatabaseOption(string path, bool select)
    {
        try
        {
            var info = ColumnarOrderRepository.InspectDatabase(path);
            var existing = DatabaseOptions.FirstOrDefault(x => string.Equals(x.FullPath, info.Path, StringComparison.OrdinalIgnoreCase));
            if (existing is not null)
            {
                if (select) SelectedDb = existing;
                return existing;
            }

            string label = $"{info.FileName}（{info.TotalRows:N0} 行 · {info.SizeMb:F0} MB）";
            var opt = new DbOption(label, info.Path, info.TotalRows, info.SizeMb);
            DatabaseOptions.Add(opt);
            if (select) SelectedDb = opt;
            return opt;
        }
        catch (Exception ex)
        {
            Status = $"检测数据库 {Path.GetFileName(path)} 失败：{ex.Message}";
            return null;
        }
    }

    private void BrowseDatabase()
    {
        var dialog = new OpenFileDialog
        {
            Title = "选择本地 SQLite 数据库（含 corrugated_order 表）",
            Filter = "SQLite 数据库 (*.db;*.sqlite;*.sqlite3)|*.db;*.sqlite;*.sqlite3|所有文件 (*.*)|*.*",
            CheckFileExists = true,
            AddToRecent = false
        };

        if (SelectedDb is not null && Path.GetDirectoryName(SelectedDb.FullPath) is { } dir && Directory.Exists(dir))
            dialog.InitialDirectory = dir;

        if (dialog.ShowDialog() == true)
        {
            var added = TryAddDatabaseOption(dialog.FileName, select: true);
            if (added is not null)
                Status = $"已切换真实数据库：{added.FullPath}（共 {added.TotalRows:N0} 行）。点击「从 SQLite 加载」开始读取。";
        }
    }

    private void CancelLoad()
    {
        _loadCts?.Cancel();
        Status = "正在取消数据库读取…";
    }

    private async Task<long> PrepareMemoryBaselineAsync(CancellationToken token)
    {
        ColumnarTable = null;
        TableHeaders = null;
        await Task.Run(() =>
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }, token);
        return GC.GetTotalMemory(false);
    }

    private IProgress<(int Loaded, int Total)> CreateProgressReporter(string dbPath, CancellationToken token)
    {
        string fileName = Path.GetFileName(dbPath);
        return new Progress<(int Loaded, int Total)>(p =>
        {
            if (token.IsCancellationRequested) return;
            double pct = p.Total > 0 ? (double)p.Loaded * 100.0 / p.Total : 0;
            Status = $"正在从 {fileName} 并行直读：{p.Loaded:N0} / {p.Total:N0} 行（{pct:F0}%）…";
        });
    }

    private async Task UpdateLoadMetricsAsync(
        ColumnarOrderRepository.LoadResult result,
        string dbPath,
        long heapBefore,
        CancellationToken token)
    {
        await Task.Run(() => GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true), token);
        long deltaBytes = Math.Max(1, GC.GetTotalMemory(false) - heapBefore);
        double actualMb = deltaBytes / (1024.0 * 1024.0);
        double bytesPerRow = (double)deltaBytes / Math.Max(1, result.RowsLoaded);
        double estPocoMb = result.RowsLoaded * (result.ColumnCount <= 20 ? 680.0 : 2500.0) / (1024.0 * 1024.0);

        string modeLabel = result.Mode switch
        {
            ColumnarOrderRepository.ColumnarLoadMode.TypedSchemaReader => "Load<CorrugatedOrder> 模型直读（零 POCO）",
            ColumnarOrderRepository.ColumnarLoadMode.SchemalessReader => "Load(reader) 无实体直读（零模型/自动列）",
            _ => "From(List<CorrugatedOrder>) 实体集合转列式"
        };

        RowCountText = $"{result.RowsLoaded:N0} 行 × {result.ColumnCount} 列";
        LoadTimeText = $"{result.ElapsedMs / 1000.0:F2} s ({result.WorkerCount} 并发读)";
        PocoCompareText = $"列式常驻 ~{actualMb:F1} MB（{bytesPerRow:F0} B/行） vs 普通 POCO 估算 ~{estPocoMb:F0} MB（省 ~{Math.Max(1, estPocoMb / Math.Max(1, actualMb)):F1}×）";
        Status = $"已通过【{modeLabel}】加载 {Path.GetFileName(dbPath)}：{result.RowsLoaded:N0} 行 × {result.ColumnCount} 列，耗时 {result.ElapsedMs / 1000.0:F2} 秒。可直接排序、右键筛选、Ctrl+F 查找！";
        RefreshMemoryMetrics();
    }

    private void Clear()
    {
        ColumnarTable = null;
        TableHeaders = null;
        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
        RowCountText = "0 行";
        LoadTimeText = "-";
        PocoCompareText = "-";
        Status = "已释放 ColumnarSheetTable 全部列数组并回收内存。";
        RefreshMemoryMetrics();
    }

    private async Task ExportAsync(SpreadsheetVisual? sheet)
    {
        if (sheet is null || ColumnarTable is null) return;
        IsBusy = true;
        Status = "正在导出当前列式表视图（超 20 万行自动走极速纯数据模式，超 104.8 万行自动多 Sheet 拆分）…";
        try
        {
            await sheet.FilterWhenIdle;
            var styleMode = sheet.DataRowCount > 200_000 ? XlsxStyleMode.None : XlsxStyleMode.LightPrint;
            if (await sheet.ExportAsync(new FileExportOptions { StyleMode = styleMode }))
                Status = $"已导出 {sheet.DataRowCount:N0} 行（样式模式={styleMode}）。";
            else
                Status = "已取消导出。";
        }
        catch (Exception ex)
        {
            Status = $"导出失败：{ex.Message}";
        }
        finally
        {
            IsBusy = false;
        }
    }

    private void RefreshMemoryMetrics()
    {
        try
        {
            double heapMb = GC.GetTotalMemory(false) / (1024.0 * 1024.0);
            using var proc = Process.GetCurrentProcess();
            double privMb = proc.PrivateMemorySize64 / (1024.0 * 1024.0);
            ManagedHeapText = $"{heapMb:F1} MB";
            PrivateMemText = $"{privMb:F1} MB";
        }
        catch { }
    }

    private static IReadOnlyList<SheetHeader> Create20ColumnHeaders() =>
    [
        SheetHeader.Column(nameof(CorrugatedOrder.OrderNo), "订单号", c => { c.Width = 152; c.MinWidth = 148; c.IsReadOnly = true; c.HorizontalContentAlignment = HorizontalAlignment.Center; }),
        SheetHeader.Column(nameof(CorrugatedOrder.OrderDate), "订单日期", c => { c.Width = 112; c.MinWidth = 108; c.StringFormat = "{0:yyyy-MM-dd}"; c.HorizontalContentAlignment = HorizontalAlignment.Center; }),
        SheetHeader.Group("订单信息",
            SheetHeader.Group("客户资料",
                SheetHeader.Column(nameof(CorrugatedOrder.CustCode), "客户编码", c => c.Width = 96),
                SheetHeader.Column(nameof(CorrugatedOrder.CustName), "客户名称", c => c.Width = 132),
                SheetHeader.Column(nameof(CorrugatedOrder.Industry), "客户行业", c => c.Width = 104)),
            SheetHeader.Group("订单执行",
                SheetHeader.Column(nameof(CorrugatedOrder.DeliveryDate), "交货日期", c => { c.Width = 112; c.StringFormat = "{0:yyyy-MM-dd}"; c.HorizontalContentAlignment = HorizontalAlignment.Center; }),
                SheetHeader.Column(nameof(CorrugatedOrder.OrderStatus), "订单状态", c => { c.Width = 96; c.HorizontalContentAlignment = HorizontalAlignment.Center; }),
                SheetHeader.Column(nameof(CorrugatedOrder.Salesman), "业务员", c => c.Width = 84),
                SheetHeader.Column(nameof(CorrugatedOrder.Plant), "生产厂区", c => c.Width = 92),
                SheetHeader.Column(nameof(CorrugatedOrder.Priority), "优先级", c => { c.Width = 82; c.HorizontalContentAlignment = HorizontalAlignment.Center; }))),
        SheetHeader.Group("产品规格",
            SheetHeader.Column(nameof(CorrugatedOrder.Product), "产品名称", c => c.Width = 128),
            SheetHeader.Column(nameof(CorrugatedOrder.BoxType), "箱型代码", c => c.Width = 86),
            SheetHeader.Column(nameof(CorrugatedOrder.Layers), "瓦楞层数", c => { c.Width = 88; c.HorizontalContentAlignment = HorizontalAlignment.Right; }),
            SheetHeader.Column(nameof(CorrugatedOrder.Flute), "楞型", c => c.Width = 76),
            SheetHeader.Column(nameof(CorrugatedOrder.BoxL), "箱长(mm)", c => { c.Width = 92; c.HorizontalContentAlignment = HorizontalAlignment.Right; }),
            SheetHeader.Column(nameof(CorrugatedOrder.BoxW), "箱宽(mm)", c => { c.Width = 92; c.HorizontalContentAlignment = HorizontalAlignment.Right; }),
            SheetHeader.Column(nameof(CorrugatedOrder.BoxH), "箱高(mm)", c => { c.Width = 92; c.HorizontalContentAlignment = HorizontalAlignment.Right; }),
            SheetHeader.Column(nameof(CorrugatedOrder.BoardThickness), "纸板厚度(mm)", c => { c.Width = 108; c.StringFormat = "{0:0.##}"; c.HorizontalContentAlignment = HorizontalAlignment.Right; }),
            SheetHeader.Column(nameof(CorrugatedOrder.DevelopL), "展开长(mm)", c => { c.Width = 104; c.HorizontalContentAlignment = HorizontalAlignment.Right; }),
            SheetHeader.Column(nameof(CorrugatedOrder.DevelopW), "展开宽(mm)", c => { c.Width = 104; c.HorizontalContentAlignment = HorizontalAlignment.Right; }))
    ];

    public void Dispose()
    {
        _metricsTimer.Stop();
        _loadCts?.Cancel();
        _loadCts?.Dispose();
        ColumnarTable = null;
    }
}
