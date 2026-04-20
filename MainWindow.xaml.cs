using System.IO;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Input;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Win32;

namespace ClassRosterCalculator;

public partial class MainWindow : Window
{
    public MainWindow()
    {
        InitializeComponent();
    }

    private void BtnSelectFile_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog
        {
            Title = "請選擇 Word 檔案",
            Filter = "Word 文件 (*.doc;*.docx)|*.doc;*.docx",
            Multiselect = false
        };

        if (dialog.ShowDialog() == true)
        {
            TxtFilePath.Text = dialog.FileName;
        }
    }

    private void BtnCalculate_Click(object sender, RoutedEventArgs e)
    {
        string filePath = TxtFilePath.Text;
        string morningRateText = TxtMorningRate.Text;
        string afternoonRateText = TxtAfternoonRate.Text;

        if (string.IsNullOrWhiteSpace(filePath))
        {
            MessageBox.Show("請先選擇檔案。", "提示", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        if (!File.Exists(filePath))
        {
            MessageBox.Show("所選檔案不存在，請重新選擇。", "錯誤", MessageBoxButton.OK, MessageBoxImage.Error);
            return;
        }

        if (string.IsNullOrWhiteSpace(morningRateText) || string.IsNullOrWhiteSpace(afternoonRateText))
        {
            MessageBox.Show("請輸入上班及下班節數單價。", "提示", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        if (!decimal.TryParse(morningRateText, out decimal morningRate) ||
            !decimal.TryParse(afternoonRateText, out decimal afternoonRate))
        {
            MessageBox.Show("單價格式不正確，請輸入有效數字。", "錯誤", MessageBoxButton.OK, MessageBoxImage.Error);
            return;
        }

        try
        {
            var records = ParseWordFile(filePath);
            foreach (var rec in records)
            {
                rec.TotalAmount = rec.TotalMorningPeriods * morningRate
                                + rec.TotalAfternoonPeriods * afternoonRate;
            }

            DgResults.ItemsSource = records.OrderBy(r => r.TeacherName).ToList();
            MessageBox.Show($"計算完成，共 {records.Count} 位教師。", "完成", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (IOException)
        {
            MessageBox.Show("無法開啟檔案，請確認檔案未被其他程式佔用。", "錯誤", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"處理檔案時發生錯誤：{ex.Message}", "錯誤", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }

    /// <summary>
    /// 解析 Word 檔案中所有簽到表，彙總每位教師的上班/下班節數。
    /// </summary>
    private static List<TeacherRecord> ParseWordFile(string filePath)
    {
        // teacher name -> (morningTotal, afternoonTotal)
        var teacherData = new Dictionary<string, (int Morning, int Afternoon)>();

        using var doc = WordprocessingDocument.Open(filePath, false);
        var body = doc.MainDocumentPart?.Document.Body
                   ?? throw new InvalidOperationException("無法讀取文件內容。");

        var tables = body.Elements<Table>();

        foreach (var table in tables)
        {
            var rows = table.Elements<TableRow>().ToList();

            foreach (var row in rows.Skip(1)) // 跳過表頭
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count < 6) continue;

                string teacherName = GetCellText(cells[2]).Trim();
                string periodText = GetCellText(cells[5]).Trim();

                // 跳過合計列與空白列
                if (string.IsNullOrWhiteSpace(teacherName)
                    || teacherName == "合計"
                    || teacherName == "上班節數"
                    || periodText.Contains("____"))
                    continue;

                ParsePeriods(periodText, out int morning, out int afternoon);

                if (teacherData.TryGetValue(teacherName, out var existing))
                {
                    teacherData[teacherName] = (existing.Morning + morning, existing.Afternoon + afternoon);
                }
                else
                {
                    teacherData[teacherName] = (morning, afternoon);
                }
            }
        }

        return teacherData.Select(kv => new TeacherRecord
        {
            TeacherName = kv.Key,
            TotalMorningPeriods = kv.Value.Morning,
            TotalAfternoonPeriods = kv.Value.Afternoon
        }).ToList();
    }

    /// <summary>
    /// 取得表格儲存格的純文字內容。
    /// </summary>
    private static string GetCellText(TableCell cell)
    {
        return string.Concat(cell.Descendants<Text>().Select(t => t.Text));
    }

    /// <summary>
    /// 解析「核發節數」欄位文字，例如 "上班:3節下班:1節"、"下班:1節"、"上班:3節"。
    /// </summary>
    private static void ParsePeriods(string text, out int morning, out int afternoon)
    {
        morning = 0;
        afternoon = 0;

        var morningMatch = Regex.Match(text, @"上班[:：](\d+)節");
        if (morningMatch.Success)
            morning = int.Parse(morningMatch.Groups[1].Value);

        var afternoonMatch = Regex.Match(text, @"下班[:：](\d+)節");
        if (afternoonMatch.Success)
            afternoon = int.Parse(afternoonMatch.Groups[1].Value);
    }

    private void NumericOnly_PreviewTextInput(object sender, TextCompositionEventArgs e)
    {
        e.Handled = !Regex.IsMatch(e.Text, @"^[0-9]+$");
    }
}

public class TeacherRecord
{
    public string TeacherName { get; set; } = string.Empty;
    public int TotalMorningPeriods { get; set; }
    public int TotalAfternoonPeriods { get; set; }
    public decimal TotalAmount { get; set; }
}
