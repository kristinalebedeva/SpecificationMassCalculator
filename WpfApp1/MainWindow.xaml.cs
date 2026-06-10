using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Xml.Linq;
using Microsoft.Win32;

namespace WpfApp1
{
    public partial class MainWindow : Window
    {
        private static readonly XNamespace WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly Regex NumberRegex = new Regex(@"[-+]?\d+(?:[\s\u00A0]?\d{3})*(?:[,.]\d+)?", RegexOptions.Compiled);
        private string _detailsFilePath;

        public MainWindow()
        {
            InitializeComponent();
        }

        private void SelectReportButton_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFileDialog
            {
                Title = "Выберите спецификацию Word",
                Filter = "Спецификация Word (*.doc;*.docx)|*.doc;*.docx|Word 2007+ (*.docx)|*.docx|Word 97-2003 (*.doc)|*.doc|Все файлы (*.*)|*.*",
                Multiselect = false
            };

            if (dialog.ShowDialog(this) != true)
            {
                return;
            }

            ReportPathTextBlock.Text = dialog.FileName;

            try
            {
                var result = AnalyzeReport(dialog.FileName);
                _detailsFilePath = SaveDetailsFile(dialog.FileName, result.Details);
                ResultTextBlock.Text = result.Summary;
                OpenDetailsButton.IsEnabled = true;
            }
            catch (Exception ex)
            {
                _detailsFilePath = null;
                OpenDetailsButton.IsEnabled = false;
                ResultTextBlock.Text = string.Format("Не удалось обработать спецификацию.{0}{1}", Environment.NewLine, ex.Message);
            }
        }

        private void OpenDetailsButton_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_detailsFilePath) || !File.Exists(_detailsFilePath))
            {
                MessageBox.Show(this, "Файл с суммируемыми данными не найден.", "Просмотр суммируемых данных", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            Process.Start(new ProcessStartInfo
            {
                FileName = _detailsFilePath,
                UseShellExecute = true
            });
        }

        private static AnalysisResult AnalyzeReport(string filePath)
        {
            if (!File.Exists(filePath))
            {
                return new AnalysisResult("Файл не найден.", "Файл не найден.");
            }

            var extension = Path.GetExtension(filePath);
            if (!string.Equals(extension, ".docx", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(extension, ".doc", StringComparison.OrdinalIgnoreCase))
            {
                return new AnalysisResult("Поддерживаются только файлы .docx и .doc.", "Поддерживаются только файлы .docx и .doc.");
            }

            var convertedFilePath = string.Empty;
            var analysisFilePath = filePath;
            const int detailColumnIndex = 6;
            if (string.Equals(extension, ".doc", StringComparison.OrdinalIgnoreCase))
            {
                convertedFilePath = ConvertDocToDocx(filePath);
                analysisFilePath = convertedFilePath;
            }

            var summary = new StringBuilder();
            var details = new StringBuilder();
            details.AppendLine(string.Format("Спецификация: {0}", filePath));
            if (!string.IsNullOrEmpty(convertedFilePath))
            {
                details.AppendLine("Формат .doc временно преобразован в .docx для расчета.");
            }

            details.AppendLine(string.Format("Дата расчета: {0:G}", DateTime.Now));
            details.AppendLine();

            try
            {
                AppendFirstMassSum(summary, details, analysisFilePath);
                summary.AppendLine();
                details.AppendLine();
                AppendSecondMassSum(summary, details, analysisFilePath, detailColumnIndex);
                summary.AppendLine();
                details.AppendLine();
                AppendThirdMassSum(summary, details, analysisFilePath, detailColumnIndex);
                return new AnalysisResult(summary.ToString(), details.ToString());
            }
            finally
            {
                if (!string.IsNullOrEmpty(convertedFilePath) && File.Exists(convertedFilePath))
                {
                    File.Delete(convertedFilePath);
                }
            }
        }

        private static string ConvertDocToDocx(string filePath)
        {
            var wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
            {
                throw new InvalidOperationException("Для обработки .doc нужен установленный Microsoft Word.");
            }

            object word = null;
            object documents = null;
            object document = null;
            var outputPath = Path.Combine(Path.GetTempPath(), string.Format("{0}_{1:N}.docx", Path.GetFileNameWithoutExtension(filePath), Guid.NewGuid()));

            try
            {
                word = Activator.CreateInstance(wordType);
                if (word == null)
                {
                    throw new InvalidOperationException("Не удалось запустить Microsoft Word.");
                }

                wordType.InvokeMember("Visible", System.Reflection.BindingFlags.SetProperty, null, word, new object[] { false });
                wordType.InvokeMember("DisplayAlerts", System.Reflection.BindingFlags.SetProperty, null, word, new object[] { 0 });

                documents = wordType.InvokeMember("Documents", System.Reflection.BindingFlags.GetProperty, null, word, null);
                document = documents.GetType().InvokeMember("Open", System.Reflection.BindingFlags.InvokeMethod, null, documents, new object[]
                {
                    filePath,
                    false,
                    true
                });

                document.GetType().InvokeMember("SaveAs2", System.Reflection.BindingFlags.InvokeMethod, null, document, new object[]
                {
                    outputPath,
                    16
                });

                return outputPath;
            }
            finally
            {
                if (document != null)
                {
                    document.GetType().InvokeMember("Close", System.Reflection.BindingFlags.InvokeMethod, null, document, new object[] { false });
                    Marshal.FinalReleaseComObject(document);
                }

                if (documents != null)
                {
                    Marshal.FinalReleaseComObject(documents);
                }

                if (word != null)
                {
                    wordType.InvokeMember("Quit", System.Reflection.BindingFlags.InvokeMethod, null, word, new object[] { false });
                    Marshal.FinalReleaseComObject(word);
                }
            }
        }

        private static string SaveDetailsFile(string sourceFilePath, string details)
        {
            var sourceName = Path.GetFileNameWithoutExtension(sourceFilePath);
            var invalidChars = Path.GetInvalidFileNameChars();
            var safeName = new string(sourceName.Select(ch => invalidChars.Contains(ch) ? '_' : ch).ToArray());
            var filePath = Path.Combine(Path.GetTempPath(), string.Format("{0}_summiruemye_dannye.txt", safeName));
            File.WriteAllText(filePath, details, Encoding.UTF8);
            return filePath;
        }

        private static void AppendFirstMassSum(StringBuilder summary, StringBuilder details, string filePath)
        {
            var matches = FindTitleMassValues(filePath).ToList();
            summary.AppendLine("Общая сумма");
            details.AppendLine("Общая сумма: значения над МАССА в таблице колонтитула титульного листа");

            if (matches.Count == 0)
            {
                summary.AppendLine("Значения не найдены.");
                details.AppendLine("Значения не найдены.");
                return;
            }

            var total = matches.Sum(match => match.Value);
            summary.AppendLine(string.Format("Сумма: {0}", FormatDecimal(total)));
            summary.AppendLine(string.Format("Найдено значений: {0}", matches.Count));
            details.AppendLine(string.Format("Сумма: {0}", FormatDecimal(total)));
            details.AppendLine(string.Format("Найдено значений: {0}", matches.Count));
            details.AppendLine("Значения:");

            foreach (var match in matches)
            {
                details.AppendLine(string.Format("- {0}", FormatDecimal(match.Value)));
            }
        }

        private static void AppendSecondMassSum(StringBuilder summary, StringBuilder details, string filePath, int columnIndex)
        {
            using (var archive = ZipFile.OpenRead(filePath))
            {
                var columnNumber = columnIndex + 1;

                summary.AppendLine("Сумма подетально");
                details.AppendLine(string.Format("Сумма подетально: числа из {0}-го столбца таблицы со второй страницы до строки Сводные данные", columnNumber));

                var matches = FindBodyValuesInColumn(archive, columnIndex, BodySection.BeforeSummary).ToList();
                if (matches.Count == 0)
                {
                    summary.AppendLine("Значения не найдены.");
                    details.AppendLine("Значения не найдены.");
                    return;
                }

                var total = matches.Sum(match => match.Value);
                summary.AppendLine(string.Format("Сумма: {0}", FormatDecimal(total)));
                summary.AppendLine(string.Format("Найдено значений: {0}", matches.Count));
                details.AppendLine(string.Format("Колонка: {0}", columnNumber));
                details.AppendLine(string.Format("Сумма: {0}", FormatDecimal(total)));
                details.AppendLine(string.Format("Найдено значений: {0}", matches.Count));
                details.AppendLine("Значения:");

                foreach (var match in matches)
                {
                    details.AppendLine(string.Format("- {0}", FormatDecimal(match.Value)));
                }
            }
        }

        private static void AppendThirdMassSum(StringBuilder summary, StringBuilder details, string filePath, int columnIndex)
        {
            using (var archive = ZipFile.OpenRead(filePath))
            {
                var columnNumber = columnIndex + 1;

                summary.AppendLine("Сумма сводных данных");
                details.AppendLine(string.Format("Сумма сводных данных: числа из {0}-го столбца после строки Сводные данные", columnNumber));

                var matches = FindBodyValuesInColumn(archive, columnIndex, BodySection.AfterSummary).ToList();
                if (matches.Count == 0)
                {
                    summary.AppendLine("Значения не найдены.");
                    details.AppendLine("Значения не найдены.");
                    return;
                }

                var total = matches.Sum(match => match.Value);
                summary.AppendLine(string.Format("Сумма: {0}", FormatDecimal(total)));
                summary.AppendLine(string.Format("Найдено значений: {0}", matches.Count));
                details.AppendLine(string.Format("Колонка: {0}", columnNumber));
                details.AppendLine(string.Format("Сумма: {0}", FormatDecimal(total)));
                details.AppendLine(string.Format("Найдено значений: {0}", matches.Count));
                details.AppendLine("Значения:");

                foreach (var match in matches)
                {
                    details.AppendLine(string.Format("- {0}", FormatDecimal(match.Value)));
                }
            }
        }

        private static IEnumerable<MassValue> FindTitleMassValues(string filePath)
        {
            using (var archive = ZipFile.OpenRead(filePath))
            {
                var parts = archive.Entries
                    .Where(entry => IsHeaderOrFooterPart(entry.FullName))
                    .OrderBy(entry => entry.FullName, StringComparer.OrdinalIgnoreCase);

                foreach (var part in parts)
                {
                    foreach (var table in ReadTables(part))
                    {
                        foreach (var value in FindTitleMassValuesInTable(table.Rows, part.FullName, table.TableIndex))
                        {
                            yield return value;
                        }
                    }
                }
            }
        }

        private static IEnumerable<MassValue> FindTitleMassValuesInTable(IList<IList<string>> rows, string partName, int tableIndex)
        {
            for (var rowIndex = 0; rowIndex < rows.Count; rowIndex++)
            {
                var row = rows[rowIndex];
                for (var columnIndex = 0; columnIndex < row.Count; columnIndex++)
                {
                    if (!ContainsIgnoreCase(row[columnIndex], "масса"))
                    {
                        continue;
                    }

                    for (var aboveRowIndex = 0; aboveRowIndex < rowIndex; aboveRowIndex++)
                    {
                        if (columnIndex >= rows[aboveRowIndex].Count)
                        {
                            continue;
                        }

                        if (HasTotalLabelOnTheLeft(rows[aboveRowIndex], columnIndex))
                        {
                            continue;
                        }

                        foreach (var number in ExtractNumbers(rows[aboveRowIndex][columnIndex]))
                        {
                            yield return new MassValue(number, partName, tableIndex, aboveRowIndex + 1, columnIndex + 1);
                        }
                    }
                }
            }
        }

        private static IEnumerable<MassValue> FindBodyValuesInColumn(ZipArchive archive, int columnIndex, BodySection section)
        {
            var documentPart = archive.GetEntry("word/document.xml");
            if (documentPart == null)
            {
                yield break;
            }

            var isAfterSummary = false;
            foreach (var table in ReadTablesFromSecondPage(documentPart))
            {
                for (var rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
                {
                    var row = table.Rows[rowIndex];
                    if (RowContainsText(row, "сводные данные"))
                    {
                        isAfterSummary = true;
                        continue;
                    }

                    if (section == BodySection.BeforeSummary && isAfterSummary)
                    {
                        yield break;
                    }

                    if (section == BodySection.AfterSummary && !isAfterSummary)
                    {
                        continue;
                    }

                    decimal number;
                    if (TryGetNumberInColumn(row, columnIndex, out number))
                    {
                        yield return new MassValue(number, "word/document.xml", table.TableIndex, rowIndex + 1, columnIndex + 1);
                    }
                }
            }
        }

        private static IEnumerable<TableData> ReadTablesFromSecondPage(ZipArchiveEntry part)
        {
            XDocument document;
            using (var stream = part.Open())
            {
                document = XDocument.Load(stream);
            }

            var body = document.Root == null ? null : document.Root.Element(WordNamespace + "body");
            if (body == null)
            {
                yield break;
            }

            var tableIndex = 0;
            var hasSeenPageBreak = false;
            var hasExplicitPageBreak = body.Descendants().Any(IsPageBreakElement);
            var hasSkippedFirstTable = false;

            foreach (var element in body.Elements())
            {
                if (IsPageBreakElement(element) || element.Descendants().Any(IsPageBreakElement))
                {
                    hasSeenPageBreak = true;
                }

                if (element.Name != WordNamespace + "tbl")
                {
                    continue;
                }

                tableIndex++;

                if (hasExplicitPageBreak)
                {
                    if (!hasSeenPageBreak)
                    {
                        continue;
                    }
                }
                else if (!hasSkippedFirstTable)
                {
                    hasSkippedFirstTable = true;
                    continue;
                }

                yield return new TableData(tableIndex, ReadTableRows(element));
            }
        }

        private static bool TryGetNumberInColumn(IList<string> row, int columnIndex, out decimal number)
        {
            number = 0;

            if (columnIndex >= row.Count)
            {
                return false;
            }

            if (HasTotalLabelOnTheLeft(row, columnIndex))
            {
                return false;
            }

            if (RowContainsHeaderText(row))
            {
                return false;
            }

            return TryParseSingleNumberCell(row[columnIndex], out number);
        }

        private static IEnumerable<TableData> ReadTables(ZipArchiveEntry part)
        {
            XDocument document;
            using (var stream = part.Open())
            {
                document = XDocument.Load(stream);
            }

            var tables = document.Descendants(WordNamespace + "tbl").ToList();

            for (var tableIndex = 0; tableIndex < tables.Count; tableIndex++)
            {
                var rows = tables[tableIndex]
                    .Elements(WordNamespace + "tr")
                    .Select(ReadRowCells)
                    .Where(row => row.Count > 0)
                    .Cast<IList<string>>()
                    .ToList();

                yield return new TableData(tableIndex + 1, rows);
            }
        }

        private static IList<IList<string>> ReadTableRows(XElement table)
        {
            return table
                .Elements(WordNamespace + "tr")
                .Select(ReadRowCells)
                .Where(row => row.Count > 0)
                .Cast<IList<string>>()
                .ToList();
        }

        private static List<string> ReadRowCells(XElement row)
        {
            var cells = new List<string>();

            foreach (var cell in row.Elements(WordNamespace + "tc"))
            {
                var text = GetCellText(cell);
                var gridSpan = GetGridSpan(cell);

                for (var i = 0; i < gridSpan; i++)
                {
                    cells.Add(text);
                }
            }

            return cells;
        }

        private static bool RowContainsText(IList<string> row, string text)
        {
            return row.Any(cell => ContainsIgnoreCase(cell, text));
        }

        private static bool RowContainsHeaderText(IList<string> row)
        {
            return row.Any(cell => ContainsIgnoreCase(cell, "масса")
                                   || cell.TrimStart().StartsWith("общ", StringComparison.OrdinalIgnoreCase));
        }

        private static bool ContainsIgnoreCase(string source, string value)
        {
            return source != null && value != null && source.IndexOf(value, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool IsHeaderOrFooterPart(string entryName)
        {
            return entryName.StartsWith("word/header", StringComparison.OrdinalIgnoreCase)
                   && entryName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)
                   || entryName.StartsWith("word/footer", StringComparison.OrdinalIgnoreCase)
                   && entryName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase);
        }

        private static string GetCellText(XElement cell)
        {
            return string.Concat(cell.Descendants(WordNamespace + "t").Select(text => text.Value)).Trim();
        }

        private static int GetGridSpan(XElement cell)
        {
            var tcPr = cell.Element(WordNamespace + "tcPr");
            var gridSpanElement = tcPr == null ? null : tcPr.Element(WordNamespace + "gridSpan");
            var value = gridSpanElement == null ? null : gridSpanElement.Attribute(WordNamespace + "val");

            int gridSpan;
            return value != null && int.TryParse(value.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out gridSpan) && gridSpan > 0
                ? gridSpan
                : 1;
        }

        private static bool IsPageBreakElement(XElement element)
        {
            return element.Name == WordNamespace + "lastRenderedPageBreak"
                   || element.Name == WordNamespace + "br"
                   && string.Equals(element.Attribute(WordNamespace + "type") == null ? null : element.Attribute(WordNamespace + "type").Value, "page", StringComparison.OrdinalIgnoreCase);
        }

        private static bool HasTotalLabelOnTheLeft(IList<string> row, int columnIndex)
        {
            for (var leftColumnIndex = columnIndex - 1; leftColumnIndex >= 0; leftColumnIndex--)
            {
                var leftCellText = row[leftColumnIndex].Trim();
                if (leftCellText.Length == 0)
                {
                    continue;
                }

                if (leftCellText.StartsWith("итог", StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }

                return false;
            }

            return false;
        }

        private static IEnumerable<decimal> ExtractNumbers(string text)
        {
            foreach (Match match in NumberRegex.Matches(text))
            {
                decimal value;
                if (TryParseNumber(match.Value, out value))
                {
                    yield return value;
                }
            }
        }

        private static bool TryParseSingleNumberCell(string text, out decimal value)
        {
            value = 0;

            var trimmed = text.Trim();
            if (trimmed.Length == 0)
            {
                return false;
            }

            var matches = NumberRegex.Matches(trimmed);
            if (matches.Count != 1 || matches[0].Value.Length != trimmed.Length)
            {
                return false;
            }

            return TryParseNumber(trimmed, out value);
        }

        private static bool TryParseNumber(string text, out decimal value)
        {
            var normalized = text
                .Replace(" ", string.Empty)
                .Replace("\u00A0", string.Empty)
                .Replace(',', '.');

            return decimal.TryParse(normalized, NumberStyles.Number, CultureInfo.InvariantCulture, out value);
        }

        private static string FormatDecimal(decimal value)
        {
            return value.ToString("0.###", CultureInfo.CurrentCulture);
        }

        private sealed class TableData
        {
            public TableData(int tableIndex, IList<IList<string>> rows)
            {
                TableIndex = tableIndex;
                Rows = rows;
            }

            public int TableIndex { get; private set; }
            public IList<IList<string>> Rows { get; private set; }
        }

        private sealed class MassValue
        {
            public MassValue(decimal value, string partName, int tableIndex, int rowIndex, int columnIndex)
            {
                Value = value;
                PartName = partName;
                TableIndex = tableIndex;
                RowIndex = rowIndex;
                ColumnIndex = columnIndex;
            }

            public decimal Value { get; private set; }
            public string PartName { get; private set; }
            public int TableIndex { get; private set; }
            public int RowIndex { get; private set; }
            public int ColumnIndex { get; private set; }
        }

        private sealed class AnalysisResult
        {
            public AnalysisResult(string summary, string details)
            {
                Summary = summary;
                Details = details;
            }

            public string Summary { get; private set; }
            public string Details { get; private set; }
        }

        private enum BodySection
        {
            BeforeSummary,
            AfterSummary
        }
    }
}

