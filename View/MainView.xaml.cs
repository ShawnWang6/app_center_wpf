using CtrlCenter.ViewModel;
using DocumentFormat.OpenXml.EMMA;
using DocumentFormat.OpenXml.Wordprocessing;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;

namespace CtrlCenter.View
{
    public partial class AppMainView : Window
    {
        private readonly MainViewModel _model;
        private readonly DispatcherTimer _layoutSaveTimer;

        public AppMainView(MainViewModel viewModel)
        {
            InitializeComponent();
            DataContext = viewModel;
            _model = viewModel;
            MainLayoutGrid.ColumnDefinitions[0].Width = new GridLength(_model.LeftPanelRatio, GridUnitType.Star);
            MainLayoutGrid.ColumnDefinitions[2].Width = new GridLength(1 - _model.LeftPanelRatio, GridUnitType.Star);
            _layoutSaveTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(500) };
            _layoutSaveTimer.Tick += LayoutSaveTimer_Tick;
            Loaded += MainWindow_Loaded;

            if (viewModel.ShowRptName)
            {
                FileColumn.Visibility = Visibility.Visible;
            }
            else
            {
                FileColumn.Visibility = Visibility.Collapsed;
            }
            SetLogViewVisible(_model.ShowLog);
        }       

        private void MainWindow_Loaded(object sender, RoutedEventArgs e)
        {
            
        }
        
        private void RptHisDataGrid_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {

            var dataGrid = sender as DataGrid;

            // 方法1：通过 SelectedItems 获取选中数量
            //int selectedCount = dataGrid.SelectedItems.Count;

            // 方法2：通过 SelectedCells 获取选中单元格数量（如果 SelectionUnit 不是 FullRow）
            // int selectedCellsCount = dataGrid.SelectedCells.Count;

            // 获取选中的具体项
            _model.SelectedRptHis = dataGrid.SelectedItems.Cast<RptHisViewModel>().ToList();
           
        }


        private DateTime LastClickTime = DateTime.Now;
        private int RickClieckTimes = 0;
        private void TopmostButton_MouseRightButtonDown(object sender, MouseButtonEventArgs e)
        {
            var span = DateTime.Now - LastClickTime;
            if (span.TotalMilliseconds < 500)
            {
                RickClieckTimes += 1;
                if  (RickClieckTimes >= 5)
                {
                    _model.ShowSimTool = !_model.ShowSimTool;
                }
            }
            else
            {
                RickClieckTimes = 0;
            }
            LastClickTime = DateTime.Now;
                
            // 阻止事件继续传播，避免触发默认菜单
            e.Handled = true;
        }

        private void MainView_SizeChanged(object sender, SizeChangedEventArgs e)
        {
            if (WindowState != WindowState.Normal)
            {
                return;
            }

            _model.UpdateWindowSize(Width, Height);
            _layoutSaveTimer.Stop();
            _layoutSaveTimer.Start();
        }

        private void GridSplitter_DragCompleted(object sender, DragCompletedEventArgs e)
        {
            var columns = MainLayoutGrid.ColumnDefinitions;
            _model.UpdateLeftPanelRatio(columns[0].ActualWidth, columns[2].ActualWidth);
        }

        private void LayoutSaveTimer_Tick(object sender, EventArgs e)
        {
            _layoutSaveTimer.Stop();
            _model.SaveLayoutSettings();
        }

        private void SetLogViewVisible(bool visible)
        {
            LogView.Visibility = visible ? Visibility.Visible : Visibility.Collapsed;

            if (visible)
            {
                DataGridRow.Height = new GridLength(130); ;                    // 三行
                ListViewRow.Height = new GridLength(1, GridUnitType.Star);  // 剩余
            }
            else
            {
                DataGridRow.Height = new GridLength(1, GridUnitType.Star);  // 填满
                ListViewRow.Height = new GridLength(0);                    // 不占位
            }
        }

        protected override void OnClosing(CancelEventArgs e)
        {
            if (_model.HasRunningMergedRptGeneration)
            {
                System.Windows.MessageBox.Show("报表正在后台生成，请稍后再关闭程序。", "提示");
                e.Cancel = true;
            }
            else
            {
                var runningApps = _model.RunningApps;
                if (!string.IsNullOrEmpty(runningApps))
                {
                    var result = System.Windows.MessageBox.Show(
                        $"【{runningApps}】 还在运行，同时也关闭他们吗?\n 选择【是】都关闭\n 选择【不】不关闭\n 选择【取消】都不关闭",
                        "确认关闭",
                        MessageBoxButton.YesNoCancel,
                        MessageBoxImage.Question);
                    if (result == MessageBoxResult.Yes)
                    {
                        _model.CloseRunningApps();
                    }
                    if (result == MessageBoxResult.Cancel)
                    {
                        e.Cancel = true;
                    }
                }
            }

            if (!e.Cancel)
            {
                _layoutSaveTimer.Stop();
                _model.SaveLayoutSettings();
                var cacheError = _model.SaveMergedRptCache();
                if (!string.IsNullOrEmpty(cacheError))
                {
                    System.Windows.MessageBox.Show(cacheError, "提示");
                }
            }
            base.OnClosing(e);
        }

    }
}
