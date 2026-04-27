using System.Data;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using ExcelDataReader;

namespace WpfApp1
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();

       
            var defaultPath = @"C:\Users\12d\Desktop\wpf\111105 Eszközlista.xlsx";
      

            if (System.IO.File.Exists(defaultPath))
            {
                LoadExcelFromPath(defaultPath);
            }
            else
            {
                
            }
        }

        private void LoadExcelFromPath(string path)
        {
            System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);

            try
            {
              
                using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                using var reader = ExcelReaderFactory.CreateReader(stream);

                var conf = new ExcelDataSetConfiguration()
                {
                    ConfigureDataTable = _ => new ExcelDataTableConfiguration() { UseHeaderRow = true }
                };

                var result = reader.AsDataSet(conf);
                if (result == null || result.Tables.Count == 0)
                {
                    MessageBox.Show(this, "A fájl nem tartalmaz munkalapokat.", "Hiba", MessageBoxButton.OK, MessageBoxImage.Error);
                    dataGrid.ItemsSource = null;
                    return;
                }

                var table = result.Tables[0];
                dataGrid.ItemsSource = table.DefaultView;
            }
            catch (System.Exception)
            {
                dataGrid.ItemsSource = null;
                throw;
            }
        }
    }
}