using CsvHelper;
using CsvHelper.Configuration;
using Microsoft.Win32;
using OutlookOkan.Properties;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;

namespace OutlookOkan.Handlers
{
    internal static class CsvFileHandler
    {
        /// <summary>
        /// CSVの読み書きの設定を作成する。区切り文字は、Windowsの地域の設定によって「,」か「;」などになる。
        /// </summary>
        private static CsvConfiguration CreateConfig() => new CsvConfiguration(CultureInfo.CurrentCulture)
        {
            HasHeaderRecord = false,
            MissingFieldFound = null,
            //読み込む時に区切り文字と間違えないように、「,」か「;」を含む値は引用符で囲む。
            ShouldQuote = args => ConfigurationFunctions.ShouldQuote(args) || args.Field?.IndexOfAny(new[] { ',', ';' }) >= 0
        };

        /// <summary>
        /// 設定ファイル(CSV)の設置個所は下記で固定。
        /// C:\Users\USERNAME\AppData\Roaming\Noraneko\OutlookOkan\
        /// </summary>
        private static readonly string DirectoryPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Noraneko\\OutlookOkan\\");

        /// <summary>
        /// CSVファイルを読み込む。Windowsの地域の設定が違うPCで保存されたCSVも読み込む。
        /// </summary>
        /// <param name="classMapType">ClassMapの型</param>
        /// <param name="filePath">CSVファイルのパス</param>
        /// <returns>読み込んだ設定</returns>
        private static List<T> ReadRecords<T>(Type classMapType, string filePath) where T : class
        {
            var text = File.ReadAllText(filePath, Encoding.UTF8);
            var delimiter = CreateConfig().Delimiter;
            var classMap = (ClassMap)Activator.CreateInstance(classMapType);

            //1列だけの設定には区切り文字が無いため、値に含まれる「,」や「;」を区切り文字と間違えないように、判定しない。
            var columnCount = classMap.MemberMaps.Count;
            if (columnCount == 1) return ParseRecords<T>(classMap, text, delimiter);

            //引用符で囲まれた値に含まれる「,」や「;」は、区切り文字ではないため、取り除いてから探す。
            var unquotedText = Regex.Replace(text, "\"[^\"]*\"", "\"\"");
            var otherDelimiter = new[] { ",", ";" }.FirstOrDefault(x => x != delimiter && unquotedText.Contains(x));
            if (otherDelimiter is null) return ParseRecords<T>(classMap, text, delimiter);
            if (!unquotedText.Contains(delimiter)) return ParseRecords<T>(classMap, text, otherDelimiter);

            try
            {
                return ParseRecords<T>(classMap, text, delimiter);
            }
            catch (CsvHelperException) when (unquotedText.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).All(x => x.Split(otherDelimiter[0]).Length == columnCount))
            {
                //別の地域の設定で保存されたCSVの値に、今の地域の設定の区切り文字が含まれている場合。
                return ParseRecords<T>(classMap, text, otherDelimiter);
            }
        }

        private static List<T> ParseRecords<T>(ClassMap classMap, string text, string delimiter) where T : class
        {
            var config = CreateConfig();
            config.Delimiter = delimiter;

            using (var reader = new StringReader(text))
            using (var csv = new CsvReader(reader, config))
            {
                csv.Context.RegisterClassMap(classMap);
                return csv.GetRecords<T>().ToList();
            }
        }

        internal static List<T> ReadCsv<T>(Type classMapType, string fileName) where T : class
        {
            var fullPath = Path.Combine(DirectoryPath, fileName);
            if (!File.Exists(fullPath))
            {
                return new List<T>();
            }

            return ReadRecords<T>(classMapType, fullPath);
        }

        internal static void AppendCsv(Type classMapType, string fileName, object record)
        {
            var fullPath = Path.Combine(DirectoryPath, fileName);

            if (!File.Exists(fullPath))
            {
                var records = new List<object> { record };
                CreateOrReplaceCsv(classMapType, fileName, records);
                return;
            }

            using (var writer = new StreamWriter(fullPath, true, Encoding.UTF8))
            using (var csv = new CsvWriter(writer, CreateConfig()))
            {
                csv.Context.RegisterClassMap(classMapType);
                csv.WriteRecord(record);
                writer.Flush();
            }
        }

        internal static void CreateOrReplaceCsv(Type classMapType, string fileName, IEnumerable<object> records, string directoryPath = null)
        {
            var targetDirectory = directoryPath ?? DirectoryPath;
            if (!Directory.Exists(targetDirectory))
            {
                Directory.CreateDirectory(targetDirectory);
            }

            var fullPath = Path.Combine(targetDirectory, fileName);

            using (var writer = new StreamWriter(fullPath, false, Encoding.UTF8))
            using (var csv = new CsvWriter(writer, CreateConfig()))
            {
                csv.Context.RegisterClassMap(classMapType);
                csv.WriteRecords(records);
                writer.Flush();
            }
        }

        internal static List<T> ImportCsv<T>(Type classMapType) where T : class
        {
            _ = MessageBox.Show(Resources.CSVImportAlert, Resources.AppName, MessageBoxButton.OK);

            var openFileDialog = new OpenFileDialog
            {
                Title = Resources.SelectCSVFile,
                InitialDirectory = @"C:\",
                Filter = "CSV|*.csv"
            };

            var importPath = openFileDialog.ShowDialog() ?? false ? openFileDialog.FileName : null;
            if (importPath is null) return new List<T>();

            try
            {
                return ReadRecords<T>(classMapType, importPath);
            }
            catch (CsvHelperException ex)
            {
                _ = MessageBox.Show(Resources.ImportFailed + ex, Resources.AppName, MessageBoxButton.OK);
                return new List<T>();
            }
        }

        internal static void ExportCsv(Type classMapType, IEnumerable<object> records, string defaultFileName)
        {
            var saveFileDialog = new SaveFileDialog
            {
                Title = Resources.SelectSaveDestination,
                InitialDirectory = @"C:\",
                Filter = "CSV|*.csv",
                CreatePrompt = true,
                FileName = defaultFileName
            };

            if (!saveFileDialog.ShowDialog() ?? false) return;
            try
            {
                CreateOrReplaceCsv(classMapType, saveFileDialog.FileName, records);
                _ = MessageBox.Show(Resources.SuccessfulExport, Resources.AppName, MessageBoxButton.OK);
            }
            catch (Exception e)
            {
                _ = MessageBox.Show(Resources.ExportFailed + e, Resources.AppName, MessageBoxButton.OK);
            }
        }
    }
}