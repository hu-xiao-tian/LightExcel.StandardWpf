using System.Windows.Controls;
using LightExcel.StandardWpf.ViewModels;

namespace LightExcel.StandardWpf.Views.Pages;

/// <summary>
/// “列式纯内存 · 真实数据库”演示页（极薄 View，所有状态与命令全在 ViewModel）。
/// </summary>
public partial class ColumnarMemoryPage : UserControl, ITestPage
{
    private readonly ColumnarMemoryPageViewModel _viewModel;

    public ColumnarMemoryPage(ColumnarMemoryPageViewModel viewModel)
    {
        _viewModel = viewModel;
        InitializeComponent();
        DataContext = viewModel;
    }

    public string Title => "列式纯内存 · 200万库";
    public string Description => "真实 SQLite 直读 ColumnarSheetTable · 零 POCO · 字典压缩 · 多核排序筛选";
    public string Glyph => "◫";
    public object ContentView => this;

    public void Dispose() => _viewModel.Dispose();
}
