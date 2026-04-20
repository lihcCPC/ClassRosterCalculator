using System.IO;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Win32;

namespace ClassRosterCalculator;

public partial class MainWindow : Window
{
    // 用來過濾非教師名稱的關鍵字
    private static readonly HashSet<string> InvalidNames =
        ["合計", "上班節數", "下班節數", ""];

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
            var grouped = ParseWordFileGrouped(filePath);
            DisplayGroupedResults(grouped, morningRate, afternoonRate);
            MessageBox.Show("計算完成！", "完成", MessageBoxButton.OK, MessageBoxImage.Information);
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
    /// 解析 Word 檔案，回傳以標題為 key、教師清單為 value 的有序列表。
    /// </summary>
    private static List<(string Title, List<TeacherRecord> Records)> ParseWordFileGrouped(string filePath)
    {
        var result = new List<(string Title, List<TeacherRecord> Records)>();

        using var doc = WordprocessingDocument.Open(filePath, false);
        var body = doc.MainDocumentPart?.Document.Body
                   ?? throw new InvalidOperationException("無法讀取文件內容。");

        // 收集段落標題與表格的對應關係
        var titles = new List<string>();
        var tables = new List<Table>();

        string lastTitle = "";
        foreach (var element in body.ChildElements)
        {
            if (element is Paragraph p)
            {
                string text = string.Concat(p.Descendants<Text>().Select(t => t.Text)).Trim();
                if (!string.IsNullOrEmpty(text))
                    lastTitle = text;
            }
            else if (element is Table tbl)
            {
                titles.Add(lastTitle);
                tables.Add(tbl);
            }
        }

        for (int i = 0; i < tables.Count; i++)
        {
            var teacherData = new Dictionary<string, (int Morning, int Afternoon)>();
            var rows = tables[i].Elements<TableRow>().ToList();

            foreach (var row in rows.Skip(1)) // 跳過表頭
            {
                var cells = row.Elements<TableCell>().ToList();
                if (cells.Count < 6) continue;

                string teacherName = GetCellText(cells[2]).Trim();
                string periodText = GetCellText(cells[5]).Trim();

                if (!IsValidTeacherName(teacherName)) continue;

                ParsePeriods(periodText, out int morning, out int afternoon);
                if (morning == 0 && afternoon == 0) continue;

                if (teacherData.TryGetValue(teacherName, out var existing))
                    teacherData[teacherName] = (existing.Morning + morning, existing.Afternoon + afternoon);
                else
                    teacherData[teacherName] = (morning, afternoon);
            }

            var records = teacherData
                .Select(kv => new TeacherRecord
                {
                    TeacherName = kv.Key,
                    TotalMorningPeriods = kv.Value.Morning,
                    TotalAfternoonPeriods = kv.Value.Afternoon
                })
                .OrderBy(r => r.TeacherName)
                .ToList();

            result.Add((titles[i], records));
        }

        return result;
    }

    /// <summary>
    /// 判斷是否為有效的教師姓名。
    /// </summary>
    private static bool IsValidTeacherName(string name)
    {
        if (string.IsNullOrWhiteSpace(name)) return false;
        if (InvalidNames.Contains(name)) return false;
        if (name.Contains("____")) return false;
        if (name.Contains("節數")) return false;
        if (Regex.IsMatch(name, @"^[_\d\s]+$")) return false;
        return true;
    }

    /// <summary>
    /// 動態產生分組 DataGrid 與總計表。
    /// </summary>
    private void DisplayGroupedResults(
        List<(string Title, List<TeacherRecord> Records)> grouped,
        decimal morningRate, decimal afternoonRate)
    {
        ResultsPanel.Children.Clear();

        var grandTotal = new Dictionary<string, (int Morning, int Afternoon)>();

        foreach (var (title, records) in grouped)
        {
            foreach (var rec in records)
            {
                rec.TotalAmount = rec.TotalMorningPeriods * morningRate
                                + rec.TotalAfternoonPeriods * afternoonRate;

                if (grandTotal.TryGetValue(rec.TeacherName, out var existing))
                    grandTotal[rec.TeacherName] = (existing.Morning + rec.TotalMorningPeriods,
                                                    existing.Afternoon + rec.TotalAfternoonPeriods);
                else
                    grandTotal[rec.TeacherName] = (rec.TotalMorningPeriods, rec.TotalAfternoonPeriods);
            }

            ResultsPanel.Children.Add(new TextBlock
            {
                Text = title,
                FontSize = 15,
                FontWeight = FontWeights.Bold,
                Margin = new Thickness(0, 12, 0, 4),
                Foreground = new SolidColorBrush(System.Windows.Media.Color.FromRgb(0x33, 0x33, 0x99))
            });

            ResultsPanel.Children.Add(CreateDataGrid(records));
        }

        // ── 總計表 ──
        var totalRecords = grandTotal
            .Select(kv => new TeacherRecord
            {
                TeacherName = kv.Key,
                TotalMorningPeriods = kv.Value.Morning,
                TotalAfternoonPeriods = kv.Value.Afternoon,
                TotalAmount = kv.Value.Morning * morningRate + kv.Value.Afternoon * afternoonRate
            })
            .OrderBy(r => r.TeacherName)
            .ToList();

        ResultsPanel.Children.Add(new TextBlock
        {
            Text = "══ 全部月份總計 ══",
            FontSize = 16,
            FontWeight = FontWeights.Bold,
            Margin = new Thickness(0, 20, 0, 4),
            Foreground = new SolidColorBrush(System.Windows.Media.Color.FromRgb(0xCC, 0x33, 0x00))
        });

        var totalGrid = CreateDataGrid(totalRecords);
        totalGrid.AlternatingRowBackground = new SolidColorBrush(System.Windows.Media.Color.FromRgb(0xFF, 0xF0, 0xE0));
        ResultsPanel.Children.Add(totalGrid);
    }

    private static DataGrid CreateDataGrid(List<TeacherRecord> records)
    {
        var dg = new DataGrid
        {
            AutoGenerateColumns = false,
            IsReadOnly = true,
            CanUserAddRows = false,
            FontSize = 14,
            HeadersVisibility = DataGridHeadersVisibility.Column,
            AlternatingRowBackground = new SolidColorBrush(System.Windows.Media.Color.FromRgb(0xF0, 0xF0, 0xF0)),
            MaxHeight = 300,
            Margin = new Thickness(0, 0, 0, 4),
            ItemsSource = records
        };

        dg.Columns.Add(new DataGridTextColumn
        {
            Header = "教師姓名",
            Binding = new System.Windows.Data.Binding("TeacherName"),
            Width = new DataGridLength(1, DataGridLengthUnitType.Star)
        });
        dg.Columns.Add(new DataGridTextColumn
        {
            Header = "上班節數",
            Binding = new System.Windows.Data.Binding("TotalMorningPeriods"),
            Width = new DataGridLength(1, DataGridLengthUnitType.Star)
        });
        dg.Columns.Add(new DataGridTextColumn
        {
            Header = "下班節數",
            Binding = new System.Windows.Data.Binding("TotalAfternoonPeriods"),
            Width = new DataGridLength(1, DataGridLengthUnitType.Star)
        });
        dg.Columns.Add(new DataGridTextColumn
        {
            Header = "應核發金額",
            Binding = new System.Windows.Data.Binding("TotalAmount") { StringFormat = "N0" },
            Width = new DataGridLength(1, DataGridLengthUnitType.Star)
        });

        return dg;
    }

    private static string GetCellText(TableCell cell)
    {
        return string.Concat(cell.Descendants<Text>().Select(t => t.Text));
    }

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
