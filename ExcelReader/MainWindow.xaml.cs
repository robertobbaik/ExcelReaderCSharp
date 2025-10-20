using ClosedXML.Excel;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Forms;
using System.Xml;
using MessageBox = System.Windows.MessageBox;
using OpenFileDialog = Microsoft.Win32.OpenFileDialog;

namespace ExcelReaderWPF
{
    public partial class MainWindow : Window
    {
        private XLWorkbook currentWorkbook;
        private string currentFile;
        private string outputDirectory;
        private List<string> sheetNames;
        private string currentSheet;

        public MainWindow()
        {
            InitializeComponent();
            sheetNames = new List<string>();
        }

        private void BtnSelectFile_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dialog = new OpenFileDialog
            {
                Title = "Excel 파일 선택",
                Filter = "Excel files (*.xlsx;*.xls)|*.xlsx;*.xls|All files (*.*)|*.*"
            };

            if (dialog.ShowDialog() == true)
            {
                currentFile = dialog.FileName;
                LabelPath.Content = $"선택된 파일: {currentFile}";
                LoadSheetNames(currentFile);
            }
        }

        private void BtnSelectFolder_Click(object sender, RoutedEventArgs e)
        {
            using (var dialog = new FolderBrowserDialog())
            {
                dialog.Description = "변환할 Excel 파일이 있는 폴더 선택";

                if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    SelectAndConvertFolder(dialog.SelectedPath);
                }
            }
        }

        private void BtnSelectOutputDir_Click(object sender, RoutedEventArgs e)
        {
            using (var dialog = new FolderBrowserDialog())
            {
                dialog.Description = "저장 폴더 선택";

                if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    outputDirectory = dialog.SelectedPath;
                    LabelOutputDir.Content = $"저장 폴더: {outputDirectory}";
                    LabelOutputDir.Foreground = System.Windows.Media.Brushes.Blue;
                }
            }
        }

        private void BtnGenerateCurrent_Click(object sender, RoutedEventArgs e)
        {
            GenerateCurrentSheet();
        }

        private void BtnGenerateAll_Click(object sender, RoutedEventArgs e)
        {
            GenerateAllSheets();
        }

        private void LoadSheetNames(string filePath)
        {
            try
            {
                currentWorkbook = new XLWorkbook(filePath);
                sheetNames = currentWorkbook.Worksheets.Select(ws => ws.Name).ToList();

                ComboSheet.ItemsSource = sheetNames;

                if (sheetNames.Any())
                {
                    ComboSheet.SelectedIndex = 0;
                    currentSheet = sheetNames[0];
                    LabelClassName.Content = SanitizeClassName(currentSheet);
                    PreviewSheet(currentSheet);

                    BtnGenerateAll.IsEnabled = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"시트 이름을 불러오는 중 오류가 발생했습니다:\n{ex.Message}", "오류", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void ComboSheet_SelectionChanged(object sender, System.Windows.Controls.SelectionChangedEventArgs e)
        {
            if (ComboSheet.SelectedItem != null)
            {
                currentSheet = ComboSheet.SelectedItem.ToString();
                LabelClassName.Content = SanitizeClassName(currentSheet);
                PreviewSheet(currentSheet);
            }
        }

        private void PreviewSheet(string sheetName)
        {
            try
            {
                var worksheet = currentWorkbook.Worksheet(sheetName);
                var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 0;
                var lastCol = worksheet.LastColumnUsed()?.ColumnNumber() ?? 0;

                TextResult.Clear();
                TextResult.AppendText($"=== Excel 데이터 미리보기 (시트: {sheetName}) ===\n\n");

                if (lastRow >= 2)
                {
                    TextResult.AppendText("첫 번째 행 (변수명):\n");
                    for (int col = 1; col <= lastCol; col++)
                    {
                        TextResult.AppendText($"{worksheet.Cell(1, col).Value} ");
                    }
                    TextResult.AppendText("\n\n");

                    TextResult.AppendText("두 번째 행 (자료형):\n");
                    for (int col = 1; col <= lastCol; col++)
                    {
                        TextResult.AppendText($"{worksheet.Cell(2, col).Value} ");
                    }
                    TextResult.AppendText("\n\n");

                    // 무시되는 컬럼 확인
                    var ignoredColumns = new List<string>();
                    for (int col = 1; col <= lastCol; col++)
                    {
                        var varName = worksheet.Cell(1, col).Value.ToString();
                        if (varName.StartsWith("~"))
                        {
                            ignoredColumns.Add(varName);
                        }
                    }

                    if (ignoredColumns.Any())
                    {
                        TextResult.AppendText($"무시되는 컬럼: {string.Join(", ", ignoredColumns)}\n\n");
                    }
                }

                TextResult.AppendText($"\n총 행 수: {lastRow}");
                TextResult.AppendText($"\n총 열 수: {lastCol}");

                BtnGenerateCurrent.IsEnabled = true;

                MessageBox.Show($"시트 '{sheetName}'를 성공적으로 읽었습니다!\n행 수: {lastRow}", "성공", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"파일을 읽는 중 오류가 발생했습니다:\n{ex.Message}", "오류", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void GenerateCurrentSheet()
        {
            if (currentWorkbook == null || string.IsNullOrEmpty(currentSheet))
            {
                MessageBox.Show("먼저 Excel 파일을 선택해주세요!", "경고", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            try
            {
                var worksheet = currentWorkbook.Worksheet(currentSheet);
                var className = SanitizeClassName(currentSheet);
                var outputDir = string.IsNullOrEmpty(outputDirectory) ? Path.GetDirectoryName(currentFile) : outputDirectory;

                var csCode = CreateCSharpClass(worksheet, className);
                var jsonData = CreateJsonData(worksheet);

                TextResult.Clear();
                TextResult.AppendText($"=== 생성된 C# 클래스 (시트: {currentSheet}) ===\n\n");
                TextResult.AppendText(csCode);
                TextResult.AppendText("\n\n=== 생성된 JSON 데이터 ===\n\n");
                TextResult.AppendText(JsonConvert.SerializeObject(jsonData, Formatting.Indented));

                // 파일 저장
                var csPath = Path.Combine(outputDir, $"{className}.cs");
                var jsonPath = Path.Combine(outputDir, $"{className}.json");

                File.WriteAllText(csPath, csCode, Encoding.UTF8);
                File.WriteAllText(jsonPath, JsonConvert.SerializeObject(jsonData, Formatting.Indented), Encoding.UTF8);

                MessageBox.Show($"시트 '{currentSheet}'에서 파일이 생성되었습니다!\n\nC# 클래스: {csPath}\nJSON 데이터: {jsonPath}", "성공", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"파일 생성 중 오류가 발생했습니다:\n{ex.Message}", "오류", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void GenerateAllSheets()
        {
            if (currentWorkbook == null || !sheetNames.Any())
            {
                MessageBox.Show("먼저 Excel 파일을 선택해주세요!", "경고", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var outputDir = string.IsNullOrEmpty(outputDirectory) ? Path.GetDirectoryName(currentFile) : outputDirectory;

            TextResult.Clear();
            TextResult.AppendText("=== 모든 시트 변환 시작 ===\n\n");

            int successCount = 0;
            int failCount = 0;
            var generatedFiles = new List<string>();

            foreach (var sheetName in sheetNames)
            {
                try
                {
                    TextResult.AppendText($"처리 중: {sheetName}...\n");

                    var worksheet = currentWorkbook.Worksheet(sheetName);
                    var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 0;

                    if (lastRow < 2)
                    {
                        TextResult.AppendText("  ⚠️  건너뜀: 데이터 부족\n\n");
                        failCount++;
                        continue;
                    }

                    var className = SanitizeClassName(sheetName);
                    var csCode = CreateCSharpClass(worksheet, className);
                    var jsonData = CreateJsonData(worksheet);

                    var csPath = Path.Combine(outputDir, $"{className}.cs");
                    var jsonPath = Path.Combine(outputDir, $"{className}.json");

                    File.WriteAllText(csPath, csCode, Encoding.UTF8);
                    File.WriteAllText(jsonPath, JsonConvert.SerializeObject(jsonData, Formatting.Indented), Encoding.UTF8);

                    TextResult.AppendText($"  ✅ 성공: {className}.cs, {className}.json\n\n");
                    generatedFiles.Add($"{className}.cs");
                    generatedFiles.Add($"{className}.json");
                    successCount++;
                }
                catch (Exception ex)
                {
                    TextResult.AppendText($"  ❌ 실패: {ex.Message}\n\n");
                    failCount++;
                }
            }

            TextResult.AppendText("=== 변환 완료 ===\n");
            TextResult.AppendText($"성공: {successCount}개 시트\n");
            TextResult.AppendText($"실패: {failCount}개 시트\n");
            TextResult.AppendText($"저장 위치: {outputDir}\n\n");
            TextResult.AppendText("생성된 파일:\n");
            foreach (var file in generatedFiles)
            {
                TextResult.AppendText($"  - {file}\n");
            }

            MessageBox.Show($"모든 시트 변환 완료!\n\n성공: {successCount}개\n실패: {failCount}개\n\n저장 위치: {outputDir}", "완료", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private void SelectAndConvertFolder(string folderPath)
        {
            var outputDir = string.IsNullOrEmpty(outputDirectory) ? folderPath : outputDirectory;

            var excelFiles = Directory.GetFiles(folderPath, "*.xlsx").ToList();
            excelFiles.AddRange(Directory.GetFiles(folderPath, "*.xls"));

            if (!excelFiles.Any())
            {
                MessageBox.Show("선택한 폴더에 Excel 파일이 없습니다!", "경고", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            TextResult.Clear();
            TextResult.AppendText("=== 폴더 내 모든 Excel 파일 변환 시작 ===\n");
            TextResult.AppendText($"폴더: {folderPath}\n");
            TextResult.AppendText($"발견된 파일: {excelFiles.Count}개\n\n");

            int totalSuccess = 0;
            int totalFail = 0;
            var generatedFiles = new List<string>();

            foreach (var filePath in excelFiles)
            {
                var fileName = Path.GetFileName(filePath);
                TextResult.AppendText($"{'=',60}\n");
                TextResult.AppendText($"📄 파일: {fileName}\n");
                TextResult.AppendText($"{'=',60}\n");

                try
                {
                    using (var workbook = new XLWorkbook(filePath))
                    {
                        var sheets = workbook.Worksheets.Select(ws => ws.Name).ToList();
                        TextResult.AppendText($"시트 개수: {sheets.Count}개\n\n");

                        foreach (var sheetName in sheets)
                        {
                            try
                            {
                                TextResult.AppendText($"  처리 중: {sheetName}...\n");

                                var worksheet = workbook.Worksheet(sheetName);
                                var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 0;

                                if (lastRow < 2)
                                {
                                    TextResult.AppendText("    ⚠️  건너뜀: 데이터 부족\n");
                                    totalFail++;
                                    continue;
                                }

                                var className = SanitizeClassName(sheetName);
                                var csCode = CreateCSharpClass(worksheet, className);
                                var jsonData = CreateJsonData(worksheet);

                                var csPath = Path.Combine(outputDir, $"{className}.cs");
                                var jsonPath = Path.Combine(outputDir, $"{className}.json");

                                File.WriteAllText(csPath, csCode, Encoding.UTF8);
                                File.WriteAllText(jsonPath, JsonConvert.SerializeObject(jsonData, Formatting.Indented), Encoding.UTF8);

                                TextResult.AppendText($"    ✅ 성공: {className}.cs, {className}.json\n");
                                generatedFiles.Add($"{className}.cs");
                                generatedFiles.Add($"{className}.json");
                                totalSuccess++;
                            }
                            catch (Exception ex)
                            {
                                TextResult.AppendText($"    ❌ 실패: {ex.Message}\n");
                                totalFail++;
                            }
                        }
                    }

                    TextResult.AppendText("\n");
                }
                catch (Exception ex)
                {
                    TextResult.AppendText($"  ❌ 파일 읽기 실패: {ex.Message}\n\n");
                    totalFail++;
                }
            }

            TextResult.AppendText($"\n{'=',60}\n");
            TextResult.AppendText("=== 변환 완료 ===\n");
            TextResult.AppendText($"처리된 Excel 파일: {excelFiles.Count}개\n");
            TextResult.AppendText($"성공: {totalSuccess}개 시트\n");
            TextResult.AppendText($"실패: {totalFail}개 시트\n");
            TextResult.AppendText($"저장 위치: {outputDir}\n\n");
            TextResult.AppendText("생성된 파일:\n");
            foreach (var file in generatedFiles)
            {
                TextResult.AppendText($"  - {file}\n");
            }

            MessageBox.Show($"폴더 내 모든 Excel 파일 변환 완료!\n\n처리된 파일: {excelFiles.Count}개\n성공: {totalSuccess}개 시트\n실패: {totalFail}개 시트\n\n저장 위치: {outputDir}", "완료", MessageBoxButton.OK, MessageBoxImage.Information);
        }

        private string CreateCSharpClass(IXLWorksheet worksheet, string className)
        {
            var lastCol = worksheet.LastColumnUsed()?.ColumnNumber() ?? 0;
            var sb = new StringBuilder();

            sb.AppendLine("using System;");
            sb.AppendLine("using System.Collections.Generic;");
            sb.AppendLine();
            sb.AppendLine($"public class {className}");
            sb.AppendLine("{");

            var variableNames = new List<string>();
            var dataTypes = new List<string>();

            for (int col = 1; col <= lastCol; col++)
            {
                variableNames.Add(worksheet.Cell(1, col).Value.ToString().Trim());
                dataTypes.Add(worksheet.Cell(2, col).Value.ToString().Trim());
            }

            var validNames = variableNames.Where(n => !n.StartsWith("~")).ToList();
            var nameCounts = validNames.GroupBy(n => n).ToDictionary(g => g.Key, g => g.Count());
            var processedNames = new HashSet<string>();

            for (int i = 0; i < variableNames.Count; i++)
            {
                var varName = variableNames[i];
                var varType = dataTypes[i];

                if (varName.StartsWith("~") || string.IsNullOrWhiteSpace(varName))
                    continue;

                var propertyName = ToPascalCase(varName);

                if (nameCounts[varName] > 1)
                {
                    if (!processedNames.Contains(varName))
                    {
                        sb.AppendLine($"    public List<{varType}> {propertyName} {{ get; set; }}");
                        processedNames.Add(varName);
                    }
                }
                else
                {
                    sb.AppendLine($"    public {varType} {propertyName} {{ get; set; }}");
                }
            }

            sb.AppendLine("}");
            return sb.ToString();
        }

        private List<Dictionary<string, object>> CreateJsonData(IXLWorksheet worksheet)
        {
            var lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 0;
            var lastCol = worksheet.LastColumnUsed()?.ColumnNumber() ?? 0;

            var variableNames = new List<string>();
            for (int col = 1; col <= lastCol; col++)
            {
                variableNames.Add(worksheet.Cell(1, col).Value.ToString().Trim());
            }

            var validNames = variableNames.Where(n => !n.StartsWith("~")).ToList();
            var nameCounts = validNames.GroupBy(n => n).ToDictionary(g => g.Key, g => g.Count());

            var result = new List<Dictionary<string, object>>();

            for (int row = 3; row <= lastRow; row++)
            {
                var rowData = new Dictionary<string, object>();
                var processedNames = new Dictionary<string, bool>();

                for (int col = 1; col <= lastCol; col++)
                {
                    var varName = variableNames[col - 1];

                    if (varName.StartsWith("~") || string.IsNullOrWhiteSpace(varName))
                        continue;

                    var propertyName = ToPascalCase(varName);
                    var cellValue = worksheet.Cell(row, col).Value;

                    if (nameCounts[varName] > 1)
                    {
                        if (!processedNames.ContainsKey(propertyName))
                        {
                            rowData[propertyName] = new List<object>();
                            processedNames[propertyName] = true;
                        }
                        ((List<object>)rowData[propertyName]).Add(cellValue.IsBlank ? null : cellValue.ToString());
                    }
                    else
                    {
                        rowData[propertyName] = cellValue.IsBlank ? null : cellValue.ToString();
                    }
                }

                result.Add(rowData);
            }

            return result;
        }

        private string SanitizeClassName(string sheetName)
        {
            var name = sheetName.Trim();
            var specialChars = new[] { '-', '_', '.', '(', ')', '[', ']', '{', '}', '!', '@', '#', '$', '%', '^', '&', '*' };

            foreach (var ch in specialChars)
            {
                name = name.Replace(ch, ' ');
            }

            var words = name.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            return string.Join("", words.Select(w => char.ToUpper(w[0]) + w.Substring(1)));
        }

        private string ToPascalCase(string text)
        {
            text = text.Replace('_', ' ').Replace('-', ' ');
            var words = text.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            return string.Join("", words.Select(w => char.ToUpper(w[0]) + w.Substring(1)));
        }
    }
}