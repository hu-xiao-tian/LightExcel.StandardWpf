using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using LightExcel.Controls;
using LightExcel.Memory;
using LightExcel.Models;
using LightExcel.StandardWpf.Models;
using LightExcel.StandardWpf.ViewModels;
using CoreSheet = LightExcel.Engine.SpreadsheetVisual;
using StandardSheet = LightExcel.Controls.SpreadsheetVisual;

namespace LightExcel.StandardWpf.Views.Pages;

/// <summary>
/// 订单表格测试页（原主窗口内容整体搬过来）。
/// 页面自身只关心表格：列样式、筛选状态提示、错误提示。
/// </summary>
public partial class OrdersPage : UserControl, ITestPage
{
    private readonly DependencyPropertyDescriptor _filteringDescriptor;
    private readonly DependencyPropertyDescriptor _sourceDescriptor;
    private bool _disposed;

    public OrdersPage(
        OrdersPageViewModel viewModel,
        string title = "订单表格 · 三级表头",
        string description = "20 列三级表头 · 排序 / 筛选 / 合并 / 导入导出 · 100 万行上限",
        string glyph = "▦",
        bool persistLayout = true)
    {
        // 先挂 DataContext，避免 InitializeComponent 时绑定报错。
        DataContext = viewModel;
        InitializeComponent();

        Title = title;
        Description = description;
        Glyph = glyph;
        // 同一套页面代码复用两次时，列布局缓存按控件名存储会互相覆盖，
        // 第二个实例关掉持久化，各自用默认列宽。
        Sheet.SaveTableSettings = persistLayout;

        _filteringDescriptor = DependencyPropertyDescriptor.FromProperty(
            CoreSheet.IsFilteringProperty, typeof(CoreSheet));
        _sourceDescriptor = DependencyPropertyDescriptor.FromProperty(
            StandardSheet.ItemsSourceProperty, typeof(StandardSheet));

        // 方式 3（后台 code-behind）：直接用字段名或中文列标题，支持 WhenValue / When(Lambda)
        Sheet.ColumnStyles.ForColumn("生产厂区")
            .When<CorrugatedOrder>(o => o.Plant is "深圳厂" or "杭州厂", "#38BDF8");

        _filteringDescriptor.AddValueChanged(Sheet.Engine, OnFilteringChanged);
        _sourceDescriptor.AddValueChanged(Sheet, OnItemsSourceChanged);
        Sheet.Engine.ColumnOperationFailed += ShowQueryError;
        Sheet.FilterFailed += ShowQueryError;
        Sheet.CellsMerging += OnCellsMerging;
    }

    private void OnCellsMerging(object? sender, SheetCellsMergingEventArgs e)
    {
        if (BlockCrossTypeMergeToggle.IsChecked == true && e.HasMixedColumnTypes)
        {
            e.Cancel = true;
            e.Reason = "已开启「禁止跨类型合并」（CellsMerging 钩子）：不允许将不同数据类型的列合并。";
        }
    }

    public string Title { get; }

    public string Description { get; }

    public string Glyph { get; }

    private void OnItemsSourceChanged(object? sender, EventArgs e)
        => QueryStatus.Text = "";

    private void OnFilteringChanged(object? sender, EventArgs e)
    {
        if (Sheet.Engine.IsFiltering)
            QueryStatus.Text = "正在处理排序或筛选…";
        else if (Sheet.FilterError is { } error)
            ShowQueryError(error);
        else
            QueryStatus.Text = $"当前显示 {Sheet.DataRowCount:N0} 行";
    }

    private void ShowQueryError(Exception error)
    {
        QueryStatus.Text = error is EngineMemoryBudgetExceededException
            ? "查询超出引擎内存预算，保留上次结果。可减少排序列后重试。"
            : $"查询失败：{error.Message}";
    }

    private async void ClearFilter_Click(object sender, RoutedEventArgs e)
    {
        await Sheet.ClearFilterAsync();
        QueryStatus.Text = $"已清空筛选，当前显示 {Sheet.DataRowCount:N0} 行";
    }

    private void OpenColumnSettings_Click(object sender, RoutedEventArgs e)
    {
        if (!Sheet.CanUserOpenTableSettings)
        {
            QueryStatus.Text = "请先允许打开表格设置。";
            return;
        }
        Sheet.OpenTableSettings(initialTab: 1);
    }

    private void MultipleRowsToggle_Changed(object sender, RoutedEventArgs e)
    {
        if (Sheet is null) return;
        Sheet.SelectionMode = MultipleRowsToggle.IsChecked == true ? DataGridSelectionMode.Extended : DataGridSelectionMode.Single;
    }

    private void ThemeToggle_Changed(object sender, RoutedEventArgs e)
    {
        if (Sheet is null) return;
        Sheet.Theme = LightThemeToggle.IsChecked == true ? SpreadsheetTheme.Light : SpreadsheetTheme.Dark;
    }

    private void FrozenCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (Sheet is null || FrozenCombo.SelectedIndex < 0) return;
        Sheet.FrozenColumnCount = FrozenCombo.SelectedIndex;
    }

    private void ExportStyleCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (DataContext is not OrdersPageViewModel vm || ExportStyleCombo is null || ExportStyleCombo.SelectedIndex < 0) return;
        vm.ExportStyleMode = ExportStyleCombo.SelectedIndex switch
        {
            1 => LightExcel.DataExchange.XlsxStyleMode.MatchView,
            2 => LightExcel.DataExchange.XlsxStyleMode.None,
            _ => LightExcel.DataExchange.XlsxStyleMode.LightPrint
        };
    }

    /// <summary>窗口关闭时由外壳统一调用：解绑控件事件并释放 ViewModel。</summary>
    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;

        _filteringDescriptor.RemoveValueChanged(Sheet.Engine, OnFilteringChanged);
        _sourceDescriptor.RemoveValueChanged(Sheet, OnItemsSourceChanged);
        Sheet.Engine.ColumnOperationFailed -= ShowQueryError;
        Sheet.FilterFailed -= ShowQueryError;
        Sheet.CellsMerging -= OnCellsMerging;

        (DataContext as OrdersPageViewModel)?.Dispose();
    }
}
