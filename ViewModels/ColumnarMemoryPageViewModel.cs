using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Runtime;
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
    private SheetColumnCollection? _tableColumns;
    private IReadOnlyList<object>? _selectedRows;
    private int _selectedRowIndex = -1;
    private string? _loadedDbPath;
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
                _showMemoryReportCommand.NotifyCanExecuteChanged();
                _addRowCommand.NotifyCanExecuteChanged();
                _deleteSelectedCommand.NotifyCanExecuteChanged();
                _saveChangesCommand.NotifyCanExecuteChanged();
                _discardChangesCommand.NotifyCanExecuteChanged();
            }
        }
    }

    public IReadOnlyList<object>? SelectedRows
    {
        get => _selectedRows;
        set
        {
            if (SetProperty(ref _selectedRows, value))
                _deleteSelectedCommand.NotifyCanExecuteChanged();
        }
    }

    public int SelectedRowIndex
    {
        get => _selectedRowIndex;
        set => SetProperty(ref _selectedRowIndex, value);
    }

    public SheetColumnCollection? TableColumns
    {
        get => _tableColumns;
        private set => SetProperty(ref _tableColumns, value);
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
                _showMemoryReportCommand.NotifyCanExecuteChanged();
                _addRowCommand.NotifyCanExecuteChanged();
                _deleteSelectedCommand.NotifyCanExecuteChanged();
                _saveChangesCommand.NotifyCanExecuteChanged();
                _discardChangesCommand.NotifyCanExecuteChanged();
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
    private readonly RelayCommand _showMemoryReportCommand;
    private readonly RelayCommand _addRowCommand;
    private readonly RelayCommand<object?> _deleteSelectedCommand;
    private readonly AsyncRelayCommand _exportCommand;
    private readonly AsyncRelayCommand _saveChangesCommand;
    private readonly RelayCommand _discardChangesCommand;

    /// <summary>统一运行期数据操作中枢（非泛型版，兼容有实体/无实体全部 3 种列式加载模式）：统一管理汇总、增量追踪写库与零控件导出。</summary>
    public SheetController SheetController { get; } =
        new SheetController { TrackChanges = true }
            .SetSummary(CalculateColumnarSummary);

    public ICommand LoadCommand => _loadCommand;
    public ICommand CancelCommand => _cancelCommand;
    public ICommand BrowseDbCommand => _browseDbCommand;
    public ICommand ClearCommand => _clearCommand;
    public ICommand ShowMemoryReportCommand => _showMemoryReportCommand;
    public ICommand AddRowCommand => _addRowCommand;
    public ICommand DeleteSelectedCommand => _deleteSelectedCommand;
    public ICommand ExportCommand => _exportCommand;
    public ICommand SaveChangesCommand => _saveChangesCommand;
    public ICommand DiscardChangesCommand => _discardChangesCommand;

    public ColumnarMemoryPageViewModel(IEnumerable<string> initialDbPaths)
    {
        _selectedColumnCount = ColumnCountOptions[0]; // 默认 20 列
        _selectedRowLimit = RowLimitOptions[3];       // 默认 200 万行（全库）
        _selectedLoadMode = LoadModeOptions[0];       // 默认有实体模板直读 Load<CorrugatedOrder>

        _loadCommand = new AsyncRelayCommand(LoadFromSqliteAsync, () => !IsBusy && SelectedDb is not null);
        _cancelCommand = new RelayCommand(CancelLoad, () => IsBusy);
        _browseDbCommand = new RelayCommand(BrowseDatabase, () => !IsBusy);
        _clearCommand = new RelayCommand(Clear, () => !IsBusy && ColumnarTable is not null);
        _showMemoryReportCommand = new RelayCommand(ShowMemoryReport, () => !IsBusy && ColumnarTable is not null);
        _addRowCommand = new RelayCommand(AddRow, () => !IsBusy && ColumnarTable is not null);
        _deleteSelectedCommand = new RelayCommand<object?>(DeleteSelected, CanDeleteSelected);
        _exportCommand = new AsyncRelayCommand(ExportAsync, () => !IsBusy && ColumnarTable is not null);
        _saveChangesCommand = new AsyncRelayCommand(SaveChangesToSqliteAsync, () => !IsBusy && ColumnarTable is not null && !string.IsNullOrEmpty(_loadedDbPath) && SheetController.HasChanges);
        _discardChangesCommand = new RelayCommand(DiscardChanges, () => !IsBusy && ColumnarTable is not null && SheetController.HasChanges);
        SheetController.ChangesChanged += (_, _) =>
        {
            _saveChangesCommand.NotifyCanExecuteChanged();
            _discardChangesCommand.NotifyCanExecuteChanged();
        };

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
            // if (result.Table is ColumnarSheetTable<CorrugatedOrder> orders)
            // {
            //     orders.Set(x => x.BoardThickness, v => v * 1.13);
            //     orders.Where(x => x.Flute == "BC").Set(x => x.Flute, "特强BC");
            //     orders.Where(x => x.Priority == "加急" && x.Layers == 7)
            //           .Set(x => x.BoxW, v => v + 50)
            //           .Set(x => x.OrderStatus, "加急处理中");
            //     orders.Set("CalcArea", "计算面积", x => x.BoxL * x.BoxW / 1e6);
            //     int deleted = orders.Where(x => x.OrderStatus == "已完成").Delete(); // 会删掉约 144.6 万条“已完成”行
            //     long sumW = orders.Where(x => x.Priority == "加急").Sum(x => x.BoxW);
            //     int distinctN = orders.DistinctCount(x => x.OrderNo);
            // }
            // else
            // {
            //     // --- 示例 B：无实体类（Load(reader) 返回 ColumnarSheetTable），直接按 SQL 原始字段名操作 ---
            //     var rawTable = result.Table;
            //     rawTable.Set("board_thickness", r => r["board_thickness"] * 1.13);
            //     rawTable.Where(r => r["flute"] == "BC").Set("flute", "特强BC");
            //     rawTable.Set("calc_area", "计算面积", r => r["box_l"] * r["box_w"] / 1e6);
            //     double sumRaw = rawTable.Where(r => r["priority"] == "加急").Sum(r => r["box_w"]);
            // }

            // ④ 绑定到表格并更新监控指标
            //    无实体直读模式直接 TableColumns = null（由 SpreadsheetVisual 按 SQL 列名自动生成列，完全零模板）
            TableColumns = loadMode == ColumnarOrderRepository.ColumnarLoadMode.SchemalessReader
                ? null
                : (colCount == 100 ? FullOrderHeaders.Create() : Create20ColumnDefinitions());
            _loadedDbPath = dbPath;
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

    private async Task SaveChangesToSqliteAsync()
    {
        if (IsBusy || ColumnarTable is null || string.IsNullOrEmpty(_loadedDbPath) || !SheetController.HasChanges)
            return;

        var diff = SheetController.GetChanges();
        if (!diff.HasChanges) return;

        IsBusy = true;
        var sw = Stopwatch.StartNew();
        try
        {
            int affected = await ColumnarOrderRepository.SaveChangesAsync(_loadedDbPath, ColumnarTable, diff);
            sw.Stop();
            SheetController.AcceptChanges();
            RowCountText = $"{ColumnarTable.RowCount:N0} 行 × {ColumnarTable.ColumnCount} 列";
            Status = $"已将列式表变更（新增 {diff.Added.Count:N0} 行、修改 {diff.Modified.Count:N0} 行、删除 {diff.Deleted.Count:N0} 行，共影响 {affected:N0} 条 SQLite 记录）增量写回 {Path.GetFileName(_loadedDbPath)}，耗时 {sw.ElapsedMilliseconds} ms。";
        }
        catch (Exception ex)
        {
            Status = $"列式表写回 SQLite 失败：{ex.Message}";
        }
        finally
        {
            IsBusy = false;
        }
    }

    private void AddRow()
    {
        if (IsBusy || ColumnarTable is null) return;
        string newOrderNo = $"COL{DateTime.Now:yyyyMMddHHmmssfff}";
        DateTime today = DateTime.Today;

        if (ColumnarTable is ColumnarSheetTable<CorrugatedOrder> typedTable)
        {
            typedTable.AddRow(new CorrugatedOrder
            {
                OrderNo = newOrderNo,
                OrderDate = today,
                DeliveryDate = today.AddDays(7),
                CustCode = "C-NEW",
                CustName = "新客户（列式新增）",
                Industry = "电商物流",
                OrderStatus = "待排产",
                Salesman = "李婷",
                Plant = "杭州厂",
                Priority = "普通",
                Product = "瓦楞纸箱",
                BoxType = "0201",
                Layers = 5,
                Flute = "BC",
                BoardThickness = 6.5,
                BoxL = 400,
                BoxW = 300,
                BoxH = 250,
                DevelopL = 1435,
                DevelopW = 550
            });
        }
        else
        {
            ColumnarTable.AddRow(w =>
            {
                TrySetCol(ColumnarTable, w, "order_no", newOrderNo);
                TrySetCol(ColumnarTable, w, "order_date", today);
                TrySetCol(ColumnarTable, w, "delivery_date", today.AddDays(7));
                TrySetCol(ColumnarTable, w, "cust_code", "C-NEW");
                TrySetCol(ColumnarTable, w, "cust_name", "新客户（列式新增）");
                TrySetCol(ColumnarTable, w, "industry", "电商物流");
                TrySetCol(ColumnarTable, w, "order_status", "待排产");
                TrySetCol(ColumnarTable, w, "salesman", "李婷");
                TrySetCol(ColumnarTable, w, "plant", "杭州厂");
                TrySetCol(ColumnarTable, w, "priority", "普通");
                TrySetCol(ColumnarTable, w, "product", "瓦楞纸箱");
                TrySetCol(ColumnarTable, w, "box_type", "0201");
                TrySetCol(ColumnarTable, w, "layers", 5);
                TrySetCol(ColumnarTable, w, "flute", "BC");
                TrySetCol(ColumnarTable, w, "board_thickness", 6.5);
                TrySetCol(ColumnarTable, w, "box_l", 400);
                TrySetCol(ColumnarTable, w, "box_w", 300);
                TrySetCol(ColumnarTable, w, "box_h", 250);
                TrySetCol(ColumnarTable, w, "develop_l", 1435);
                TrySetCol(ColumnarTable, w, "develop_w", 550);
            });
        }

        if (IsReadOnly) IsReadOnly = false;
        RowCountText = $"{ColumnarTable.RowCount:N0} 行 × {ColumnarTable.ColumnCount} 列";
        SelectedRowIndex = ColumnarTable.RowCount - 1;
        Status = $"已在列式表末尾新增一行 {newOrderNo}（左侧绿色未保存标记，共 {SheetController.ChangedRowCount} 项待写库），点击「保存写库」即可 INSERT 到 SQLite。";
    }

    private static void TrySetCol(ColumnarSheetTable table, ColumnarRowWriter writer, string colName, object? value)
    {
        int col = table.FindColumn(colName);
        if (col >= 0) writer[col] = value;
    }

    private bool CanDeleteSelected(object? parameter)
    {
        if (IsBusy || ColumnarTable is null) return false;
        return ResolveSelectedRowIndices(parameter).Count > 0;
    }

    private void DeleteSelected(object? parameter)
    {
        if (IsBusy || ColumnarTable is null) return;
        var indices = ResolveSelectedRowIndices(parameter);
        if (indices.Count == 0) return;

        int deleted;
        if (indices.Count == 1)
        {
            int idx = indices.First();
            ColumnarTable.RemoveRowAt(idx);
            deleted = 1;
        }
        else
        {
            deleted = ColumnarTable.Where(r => indices.Contains(r.RowIndex)).Delete();
        }

        RowCountText = $"{ColumnarTable.RowCount:N0} 行 × {ColumnarTable.ColumnCount} 列";
        Status = $"已从列式表删除 {deleted:N0} 行（共 {SheetController.ChangedRowCount:N0} 项待写库）；点击「保存写库」将从 SQLite 删除，点击「放弃修改」可瞬间按原位还原！";
    }

    private HashSet<int> ResolveSelectedRowIndices(object? parameter)
    {
        var indices = new HashSet<int>();
        void TryCollect(object? candidate)
        {
            if (candidate is ColumnarSheetTable.RowRef rf && rf.IsValid)
                indices.Add(rf.RowIndex);
            else if (candidate is System.Collections.IEnumerable seq and not string)
            {
                foreach (object? item in seq)
                {
                    if (item is ColumnarSheetTable.RowRef r && r.IsValid)
                        indices.Add(r.RowIndex);
                }
            }
        }

        TryCollect(parameter);
        if (indices.Count == 0)
            TryCollect(SelectedRows);
        return indices;
    }

    private void DiscardChanges()
    {
        SheetController.RejectChanges();
        if (ColumnarTable is not null)
            RowCountText = $"{ColumnarTable.RowCount:N0} 行 × {ColumnarTable.ColumnCount} 列";
        Status = "已放弃列式表全部未保存增删改，新增行已撤销、删除行已按原位还原、修改格已恢复原值。";
    }

    private async Task<long> PrepareMemoryBaselineAsync(CancellationToken token)
    {
        ColumnarTable = null;
        TableColumns = null;
        await Task.Run(() =>
        {
            Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
            GCSettings.LargeObjectHeapCompactionMode = GCLargeObjectHeapCompactionMode.CompactOnce;
            GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
            GC.WaitForPendingFinalizers();
            GCSettings.LargeObjectHeapCompactionMode = GCLargeObjectHeapCompactionMode.CompactOnce;
            GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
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
        int actualRows = result.Table.RowCount;
        int actualCols = result.Table.ColumnCount;
        long exactDataBytes = result.Table.EstimatedMemoryBytes;
        double exactDataMb = exactDataBytes / (1024.0 * 1024.0);
        double exactBytesPerRow = (double)exactDataBytes / Math.Max(1, actualRows);
        double actualMb = deltaBytes / (1024.0 * 1024.0);
        double estPocoMb = actualRows * (actualCols <= 20 ? 680.0 : 2500.0) / (1024.0 * 1024.0);

        string modeLabel = result.Mode switch
        {
            ColumnarOrderRepository.ColumnarLoadMode.TypedSchemaReader => "Load<CorrugatedOrder> 模型直读（零 POCO）",
            ColumnarOrderRepository.ColumnarLoadMode.SchemalessReader => "Load(reader) 无实体直读（零模型/自动列）",
            _ => "From(List<CorrugatedOrder>) 实体集合转列式"
        };

        RowCountText = $"{actualRows:N0} 行 × {actualCols} 列";
        LoadTimeText = $"{result.ElapsedMs / 1000.0:F2} s ({result.WorkerCount} 并发读)";
        PocoCompareText = $"纯数据 {exactDataMb:F1} MB（{exactBytesPerRow:F1} B/行） | GC增量 {actualMb:F1} MB vs 普通 POCO 估算 ~{estPocoMb:F0} MB（省 ~{Math.Max(1, estPocoMb / Math.Max(1, exactDataMb)):F1}×）";
        Status = $"已通过【{modeLabel}】加载 {Path.GetFileName(dbPath)}：{actualRows:N0} 行 × {actualCols} 列，耗时 {result.ElapsedMs / 1000.0:F2} 秒。可直接排序、右键筛选、Ctrl+F 查找！";
        RefreshMemoryMetrics();
    }

    private void ShowMemoryReport()
    {
        if (ColumnarTable is null) return;
        string report = ColumnarTable.GetMemoryReport();
        var tb = new System.Windows.Controls.TextBox
        {
            Text = report,
            IsReadOnly = true,
            FontFamily = new System.Windows.Media.FontFamily("Consolas, Cascadia Mono, Courier New"),
            FontSize = 13,
            Background = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(15, 23, 42)),
            Foreground = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(226, 232, 240)),
            BorderThickness = new Thickness(0),
            Padding = new Thickness(12),
            VerticalScrollBarVisibility = System.Windows.Controls.ScrollBarVisibility.Auto,
            HorizontalScrollBarVisibility = System.Windows.Controls.ScrollBarVisibility.Auto
        };
        var win = new Window
        {
            Title = $"列式表真实数据内存明细（{ColumnarTable.RowCount:N0} 行 × {ColumnarTable.ColumnCount} 列 · 纯数据 {ColumnarTable.EstimatedMemoryBytes / 1048576.0:F2} MB）",
            Width = 860,
            Height = 560,
            Owner = Application.Current?.MainWindow,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Content = tb
        };
        win.ShowDialog();
    }

    private void Clear()
    {
        ColumnarTable = null;
        TableColumns = null;
        Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
        GCSettings.LargeObjectHeapCompactionMode = GCLargeObjectHeapCompactionMode.CompactOnce;
        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
        RowCountText = "0 行";
        LoadTimeText = "-";
        PocoCompareText = "-";
        Status = "已释放 ColumnarSheetTable 全部列数组并回收内存。";
        RefreshMemoryMetrics();
    }

    private async Task ExportAsync()
    {
        if (ColumnarTable is null) return;
        IsBusy = true;
        Status = "正在导出当前列式表视图（超 20 万行自动走极速纯数据模式，超 104.8 万行自动多 Sheet 拆分）…";
        try
        {
            var styleMode = ColumnarTable.RowCount > 200_000 ? XlsxStyleMode.None : XlsxStyleMode.LightPrint;
            if (await SheetController.ExportViewAsync(new FileExportOptions { StyleMode = styleMode }))
                Status = $"已导出当前列式表视图（样式模式={styleMode}）。";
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

    private static SheetColumnCollection Create20ColumnDefinitions() => new SheetColumnCollection()
        .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.OrderNo), Header = "订单号", Width = 152, MinWidth = 148, IsReadOnly = true, HorizontalContentAlignment = HorizontalAlignment.Center })
        .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.OrderDate), Header = "订单日期", Width = 112, MinWidth = 108, StringFormat = "{0:yyyy-MM-dd}", HorizontalContentAlignment = HorizontalAlignment.Center })
        .AddGroup("订单信息", g => g
            .AddGroup("客户资料", sub => sub
                .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.CustCode), Header = "客户编码", Width = 96 })
                .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.CustName), Header = "客户名称", Width = 132 })
                .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Industry), Header = "客户行业", Width = 104 }))
            .AddGroup("订单执行", sub => sub
                .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.DeliveryDate), Header = "交货日期", Width = 112, StringFormat = "{0:yyyy-MM-dd}", HorizontalContentAlignment = HorizontalAlignment.Center })
                .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.OrderStatus), Header = "订单状态", Width = 96, HorizontalContentAlignment = HorizontalAlignment.Center })
                .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Salesman), Header = "业务员", Width = 84 })
                .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Plant), Header = "生产厂区", Width = 92 })
                .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Priority), Header = "优先级", Width = 82, HorizontalContentAlignment = HorizontalAlignment.Center })))
        .AddGroup("产品规格", g => g
            .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Product), Header = "产品名称", Width = 128 })
            .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.BoxType), Header = "箱型代码", Width = 86 })
            .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Layers), Header = "瓦楞层数", Width = 88, HorizontalContentAlignment = HorizontalAlignment.Right })
            .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.Flute), Header = "楞型", Width = 76 })
            .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.BoxL), Header = "箱长(mm)", Width = 92, HorizontalContentAlignment = HorizontalAlignment.Right })
            .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.BoxW), Header = "箱宽(mm)", Width = 92, HorizontalContentAlignment = HorizontalAlignment.Right })
            .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.BoxH), Header = "箱高(mm)", Width = 92, HorizontalContentAlignment = HorizontalAlignment.Right })
            .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.BoardThickness), Header = "纸板厚度(mm)", Width = 108, StringFormat = "{0:0.##}", HorizontalContentAlignment = HorizontalAlignment.Right })
            .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.DevelopL), Header = "展开长(mm)", Width = 104, HorizontalContentAlignment = HorizontalAlignment.Right })
            .Add(new SheetColumn { BindingPath = nameof(CorrugatedOrder.DevelopW), Header = "展开宽(mm)", Width = 104, HorizontalContentAlignment = HorizontalAlignment.Right }));

    private static OrderSummary? CalculateColumnarSummary(SheetViewContext view, CancellationToken token)
    {
        if (view.RowCount == 0) return null;
        return new OrderSummary
        {
            OrderNo  = $"共 {view.RowCount:N0} 行",
            BoxL     = $"平均 {view.Average(nameof(CorrugatedOrder.BoxL), token):N1}",
            BoxW     = $"平均 {view.Average(nameof(CorrugatedOrder.BoxW), token):N1}",
            DevelopL = $"合计 {view.SumInt64(nameof(CorrugatedOrder.DevelopL), token):N0}",
            DevelopW = $"合计 {view.SumInt64(nameof(CorrugatedOrder.DevelopW), token):N0}"
        };
    }

    public void Dispose()
    {
        _metricsTimer.Stop();
        _loadCts?.Cancel();
        _loadCts?.Dispose();
        ColumnarTable = null;
    }
}
