using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using Word2Pdf.Models;
using Word2Pdf.ViewModels;

namespace Word2Pdf
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private const int DWMWA_USE_IMMERSIVE_DARK_MODE = 20;


        public MainWindow(MainViewModel vm)
        {
            InitializeComponent();
            Loaded += MainWindow_Loaded;
            DataContext = vm;
        }

        private void MainWindow_Loaded(object sender, RoutedEventArgs e)
        {
            var windowHandle = new WindowInteropHelper(this).Handle;
            int useDark = 1;
            DwmSetWindowAttribute(windowHandle, DWMWA_USE_IMMERSIVE_DARK_MODE, ref useDark, sizeof(int));
        }

        //private void DataGrid_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        //{
        //    var row = ItemsControl.ContainerFromElement((DataGrid)sender, e.OriginalSource as DependencyObject) as DataGridRow;
        //    if (row == null)
        //        return;

        //    var item = row.Item as FileItem;
        //    if (item == null)
        //        return;

        //    // Если это пустая строка — открываем диалог
        //    if (string.IsNullOrEmpty(item.FilePath))
        //    {
        //        var dialog = new Microsoft.Win32.OpenFileDialog
        //        {
        //            Filter = "Word Documents (*.docx)|*.docx"
        //        };

        //        if (dialog.ShowDialog() == true)
        //        {
        //            item.FilePath = dialog.FileName;
        //            item.OutputPath = GetOutputPath(dialog.FileName);
        //            item.Status = ConvertingStatus.NotStarted;
        //        }

        //        // Чтобы DataGrid не пытался редактировать ячейку
        //        e.Handled = true;
        //    }
        //}

        private void DataGrid_DragOver(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
                e.Effects = DragDropEffects.Copy;
            else
                e.Effects = DragDropEffects.None;

            e.Handled = true;
        }

        private void DataGrid_Drop(object sender, DragEventArgs e)
        {
            var ViewModel = (MainViewModel)DataContext;

            if (!e.Data.GetDataPresent(DataFormats.FileDrop))
                return;

            var files = (string[])e.Data.GetData(DataFormats.FileDrop);

            foreach (var path in files)
            {
                if (System.IO.Path.GetExtension(path).Equals(".docx", StringComparison.OrdinalIgnoreCase))
                {
                    ViewModel.Files.Add(new FileItem
                    {
                        FilePath = path,
                        OutputPath = ViewModel.GetOutputPath(path),
                        Status = ConvertingStatus.NotStarted
                    });
                }
            }
        }



    }


}
