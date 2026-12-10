using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using System.Globalization;
using System.Dynamic;
using System.Runtime.CompilerServices;

namespace Com.H.Excel
{
    public static class ExcelExtensions
    {

        #region OpenXml Excel type dictionary
        private static Dictionary<Type, CellValues> OpenXmlTypesDic { get; set; }
        = new Dictionary<Type, CellValues>()
        {
            {typeof(string),  CellValues.String},
            {typeof(int?), CellValues.Number},
            {typeof(decimal?), CellValues.Number },
            {typeof(double?), CellValues.Number },
            {typeof(float?), CellValues.Number },
            {typeof(long?), CellValues.Number },
            {typeof(bool?), CellValues.Boolean },
            {typeof(DateTime?), CellValues.Number },
            {typeof(int), CellValues.Number},
            {typeof(decimal), CellValues.Number },
            {typeof(double), CellValues.Number },
            {typeof(float), CellValues.Number },
            {typeof(long), CellValues.Number },
            {typeof(bool), CellValues.Boolean },
            {typeof(DateTime), CellValues.Number },
            };


        private static CellValues GetOpenXmlType(this Type type)
        {
            if (OpenXmlTypesDic.Keys.Contains(type))
                return
                    OpenXmlTypesDic[type];

            return CellValues.String;
        }


        #endregion


        #region format types

        /// <summary>
        /// https://github.com/closedxml/closedxml/wiki/NumberFormatId-Lookup-Table
        /// range.Style.NumberFormat.NumberFormatId = #;
        /// **ID**** Format Code**
        /// 0	General
        /// 1	0
        /// 2	0.00
        /// 3	#,##0
        /// 4	#,##0.00
        /// 9	0%
        /// 10	0.00%
        /// 11	0.00E+00
        /// 12	# ?/?
        /// 13	# ??/??
        /// 14	d/m/yyyy
        /// 15	d-mmm-yy
        /// 16	d-mmm
        /// 17	mmm-yy
        /// 18	h:mm tt
        /// 19	h:mm:ss tt
        /// 20	H:mm
        /// 21	H:mm:ss
        /// 22	m/d/yyyy H:mm
        /// 37	#,##0 ;(#,##0)
        /// 38	#,##0 ;[Red](#,##0)
        /// 39	#,##0.00;(#,##0.00)
        /// 40	#,##0.00;[Red](#,##0.00)
        /// 45	mm:ss
        /// 46	[h]:mm:ss
        /// 47	mmss.0
        /// 48	##0.0E+0
        /// 49	@
        /// </summary>
        private enum Formats
        {
            General = 0,
            Integer1 = 1,
            Decimal1 = 2,
            Integer2 = 3,
            Decimal2 = 4,
            IntegerPercentage = 9,
            DecimalPercentage = 10,
            DecimalScientific1 = 11,
            Date1 = 14,
            Date2 = 15,
            Date3 = 16,
            Time1 = 18,
            Time2 = 19,
            Time3 = 20,
            Time4 = 21,
            DateTime1 = 22,
            Integer3 = 37,
            Integer4 = 38,
            Decimal3 = 39,
            Decimal4 = 40,
            Time5 = 45,
            Time6 = 46,
            Time7 = 47,
            DecimalScientific2 = 48,
            Currency = 164,
            Accounting = 44,
            Date4 = 165,
            Time8 = 166,
            Fraction = 12,
            // Scientific = 11,
            Text = 49
        }

        // Built-in (spec-defined) date/time format IDs only. IDs >= 164 are CUSTOM and
        // their meaning lives in the file's <numFmts> table — they must be looked up
        // via FormatCategoryFromCustom rather than assumed.
        private static readonly uint[] DateTimeFormatIds
            = new uint[]
            {
                (uint) Formats.Date1,
                (uint) Formats.Date2,
                (uint) Formats.Date3,
                (uint) Formats.DateTime1,
                (uint) Formats.Time1,
                (uint) Formats.Time2,
                (uint) Formats.Time3,
                (uint) Formats.Time4,
                (uint) Formats.Time5,
                (uint) Formats.Time6,
                (uint) Formats.Time7,
            };
        private static readonly uint[] IntFormatIds
            = new uint[]
            {
                (uint) Formats.Integer1,
                (uint) Formats.Integer2,
                (uint) Formats.Integer3,
                (uint) Formats.Integer4,
                (uint) Formats.IntegerPercentage,
            };

        private static readonly uint[] DecimalFormatIds
            = new uint[]
            {
                (uint) Formats.Decimal1,
                (uint) Formats.Decimal2,
                (uint) Formats.Decimal3,
                (uint) Formats.Decimal4,
                (uint) Formats.DecimalPercentage,
                (uint) Formats.DecimalScientific1,
                (uint) Formats.DecimalScientific2
            };

        #endregion

        #region excel generation


        public static Stream ToExcelStream(
            List<object> list,
            string preferredTempFolderPath = null,
            string preferredTempFileName = null
            )
        {
            if (list is null)
                throw new ArgumentNullException(nameof(list));
            return ToExcelStream(list.AsEnumerable(), preferredTempFolderPath, preferredTempFileName);
        }

        public static Stream ToExcelStream(
            IList<object> list,
            string preferredTempFolderPath = null,
            string preferredTempFileName = null
            )
        {
            if (list is null)
                throw new ArgumentNullException(nameof(list));
            return ToExcelStream(list.AsEnumerable(), preferredTempFolderPath, preferredTempFileName);
        }

        /// <summary>
        /// Returns a stream reader to a temp excel file that gets deleted once the stream is closed.
        /// </summary>
        /// <param name="enumerable"></param>
        /// <param name="preferredTempFolderPath"></param>
        /// <param name="preferredTempFileName"></param>
        /// <returns></returns>
        /// <exception cref="ArgumentNullException"></exception>
        public static Stream ToExcelStream(
            this IEnumerable<object> enumerable,
            string preferredTempFolderPath = null,
            string preferredTempFileName = null
            )
        {
            if (enumerable == null)
                throw new ArgumentNullException(nameof(enumerable));
            var enumerables = new Dictionary<string, IEnumerable<object>>()
            {
                { "Sheet1", enumerable }
            };

            return ToExcelStream(
                enumerables,
                preferredTempFolderPath,
                preferredTempFileName
                );
        }
        /// <summary>
        /// Returns a stream reader to a temp excel file that gets deleted once the stream is closed.
        /// </summary>
        /// <param name="enumerables"></param>
        /// <param name="preferredTempFolderPath"></param>
        /// <param name="preferredTempFileName"></param>
        /// <returns></returns>
        public static Stream ToExcelStream(
            this IDictionary<string, IEnumerable<object>> enumerables,
            string preferredTempFolderPath = null,
            string preferredTempFileName = null
            )
        {
            string excelOutputPath = enumerables.ToExcelTempFile(preferredTempFolderPath, preferredTempFileName);
            return new FileStream(excelOutputPath, FileMode.Open, FileAccess.Read, FileShare.None, 4096, FileOptions.DeleteOnClose);
        }

        /// <summary>
        /// Generate a single sheet excel file from IEnumerable with a sheet default name is set to "Sheet1"
        /// </summary>
        /// <param name="enumerable"></param>
        /// <param name="excelOutputFilePath"></param>
        /// <exception cref="ArgumentNullException"></exception>
        public static void ToExcelFile(
            this IEnumerable<object> enumerable,
            string excelOutputFilePath
            )
        {
            if (enumerable == null)
                throw new ArgumentNullException(nameof(enumerable));

            if (string.IsNullOrWhiteSpace(excelOutputFilePath))
                throw new ArgumentNullException(nameof(excelOutputFilePath));

            if (File.Exists(excelOutputFilePath))
                File.Delete(excelOutputFilePath);

            var enumerables = new Dictionary<string, IEnumerable<object>>()
            {
                { "Sheet1", enumerable }
            };
            enumerables.ToExcelFile(excelOutputFilePath);
        }

        public static void ToExcelFile(
            this IDictionary<string, IEnumerable<object>> enumerables,
            string excelOutputFilePath
            )
        {
            if (string.IsNullOrWhiteSpace(excelOutputFilePath))
                throw new ArgumentNullException(nameof(excelOutputFilePath));
            if (File.Exists(excelOutputFilePath))
                File.Delete(excelOutputFilePath);
            string folderPath = Path.GetDirectoryName(excelOutputFilePath);
            if (!Directory.Exists(folderPath))
                Directory.CreateDirectory(folderPath);
            string fileName = Path.GetFileName(excelOutputFilePath);
            enumerables.ToExcelTempFile(folderPath, fileName);

        }
        private static string ToExcelTempFile(
            this IDictionary<string, IEnumerable<object>> enumerables,
            string preferredTempFolderPath = null,
            string preferredTempFileName = null
            )
        {
            string tempBasePath =
                Path.Combine(
                (string.IsNullOrEmpty(preferredTempFolderPath) ?
                Path.GetTempPath() : preferredTempFolderPath));

            var path =
                Path.Combine(tempBasePath,
                (string.IsNullOrEmpty(preferredTempFileName) ?
                Guid.NewGuid().ToString() + ".xlsx"
                : preferredTempFileName)).EnsureParentDirectory();

            if (File.Exists(path))
            {
                try
                {
                    File.Delete(path);
                }
                catch { }
            }

            using (StreamWriter f = File.CreateText(path))
            {
                enumerables.WriteExcel(f.BaseStream);
                f.Close();
            }
            return path;
        }


        public static void WriteExcel<T>(
            this IDictionary<string, IEnumerable<T>> enumerables,
            Stream outStream,
            bool excludeHeaders = false
            ) where T : class
            =>
            WriteExcel(
                enumerables.ToDictionary(x => x.Key, v => v.Value.AsEnumerable<object>())
                , outStream
                , excludeHeaders
            );

        public static void WriteExcel<T>(
            this IDictionary<string, List<T>> enumerables,
            Stream outStream,
            bool excludeHeaders = false
            ) where T : class
            =>
            WriteExcel(
                enumerables.ToDictionary(x => x.Key, v => v.Value.AsEnumerable<object>())
                , outStream
                , excludeHeaders
            );

        public static void WriteExcel<T>(
            this IDictionary<string, IList<T>> enumerables,
            Stream outStream,
            bool excludeHeaders = false
            ) where T : class
            =>
            WriteExcel(
                enumerables.ToDictionary(x => x.Key, v => v.Value.AsEnumerable<object>())
                , outStream
                , excludeHeaders
            );

        public static void WriteExcel(
            this IDictionary<string, List<dynamic>> enumerables,
            Stream outStream,
            bool excludeHeaders = false
            )
            =>
            WriteExcel(
                enumerables.ToDictionary(x => x.Key, v => v.Value.AsEnumerable<object>())
                , outStream
                , excludeHeaders
            );

        public static void WriteExcel(
            this IDictionary<string, IList<dynamic>> enumerables,
            Stream outStream,
            bool excludeHeaders = false
            )
            =>
            WriteExcel(
                enumerables.ToDictionary(x => x.Key, v => v.Value.AsEnumerable<object>())
                , outStream
                , excludeHeaders
            );

        private static void AddDateStyle(this WorkbookPart workbookPart)
        {
            Stylesheet styleSheet = new Stylesheet();

            var cf1 = new CellFormat
            {
                NumberFormatId = 0,
                ApplyNumberFormat = true
            };

            var cf2 = new CellFormat
            {
                NumberFormatId = 15,
                ApplyNumberFormat = true
            };

            var cfs = new CellFormats();
            cfs.Append(cf1);
            cfs.Append(cf2);
            styleSheet.CellFormats = cfs;

            styleSheet.Borders = new Borders();
            styleSheet.Borders.Append(new Border());
            styleSheet.Fills = new Fills();
            styleSheet.Fills.Append(new Fill());
            styleSheet.Fonts = new Fonts();
            styleSheet.Fonts.Append(new Font());

            workbookPart.AddNewPart<WorkbookStylesPart>();
            workbookPart.WorkbookStylesPart.Stylesheet = styleSheet;

            CellStyles css = new CellStyles();
            var cs = new CellStyle
            {
                FormatId = 0,
                BuiltinId = 0
            };
            css.Append(cs);
            css.Count = UInt32Value.FromUInt32((uint)css.ChildElements.Count);
            styleSheet.Append(css);
        }

        /// <summary>
        /// Write excel file to a stream having a single sheet represented by the data from IEnumerable
        /// </summary>
        /// <param name="enumerable"></param>
        /// <param name="outStream"></param>
        /// <param name="excludeHeaders"></param>
        /// <exception cref="ArgumentNullException"></exception>
        public static void WriteExcel(
                this IEnumerable<object> enumerable,
                Stream outStream,
                bool excludeHeaders = false
                )
        {
            if (enumerable == null)
                throw new ArgumentNullException(nameof(enumerable));
            if (outStream == null) throw new ArgumentNullException(nameof(outStream));

            WriteExcel(
            new Dictionary<string, IEnumerable<object>>()
                        {
                            { "Sheet1", enumerable }
                        },
                    outStream,
                    excludeHeaders);
        }


        // root implementation
        public static void WriteExcel(
            this IDictionary<string, IEnumerable<object>> enumerables,
            System.IO.Stream outStream,
            bool excludeHeaders = false)
        {
            try
            {
                #region initial settings
                string tempPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsx");
                SpreadsheetDocument spreadsheetDocument =
                    SpreadsheetDocument.Create(tempPath, SpreadsheetDocumentType.Workbook, true);
                // Add a WorkbookPart to the document.
                WorkbookPart workbookpart = spreadsheetDocument.AddWorkbookPart();
                workbookpart.AddDateStyle();
                workbookpart.Workbook = new Workbook();

                // Add Sheets to the Workbook.
                Sheets sheets =
                    spreadsheetDocument.WorkbookPart.Workbook.AppendChild<Sheets>(new Sheets());



                #endregion

                #region looping sheets
                var sheetNumber = 0;
                foreach (var enumerableSheet in enumerables)
                {
                    if (string.IsNullOrEmpty(enumerableSheet.Key))
                        throw new InvalidDataException("Empty sheet name in Excel is not allowed. Make sure the IDictionary<string, IEnumerable<object>> enumerables you're passing has non-empty and unique keys");
                    sheetNumber++;

                    // Add a WorksheetPart to the WorkbookPart.
                    WorksheetPart worksheetPart = workbookpart.AddNewPart<WorksheetPart>();
                    worksheetPart.Worksheet = new Worksheet(new SheetData());

                    Sheet sheet = new Sheet()
                    {
                        Id = spreadsheetDocument.WorkbookPart.GetIdOfPart(worksheetPart),
                        SheetId = (UInt32)sheetNumber,
                        Name = enumerableSheet.Key
                    };

                    sheets.Append(sheet);
                    if (enumerableSheet.Value is null) continue;
                    SheetData sheetData = worksheetPart.Worksheet.GetFirstChild<SheetData>();

                    bool headersSet = false;
                    // looping data rows to fill excel sheet
                    foreach (var item in enumerableSheet.Value)
                    {
                        var properties = item?.GetCachedProperties()?.ToList();
                        if (properties == null || properties.Count < 1) continue;
                        #region headers
                        if (!excludeHeaders && !headersSet)
                        {
                            sheetData.Append(
                            new Row(
                            properties.Select(pInfo => new Cell()
                            {
                                CellValue = new CellValue(pInfo.Name),
                                DataType = new EnumValue<CellValues>(CellValues.String)
                            })));
                            headersSet = true;
                        }
                        #endregion

                        Cell GetCell((string Name, PropertyInfo Info) pInfo)
                        {
                            object valueRaw = pInfo.Info.GetValue(item);

                            // Empty cell with no DataType / no <v> is valid OpenXml regardless of column type.
                            // Avoids emitting an empty <v/> under a Number/Boolean DataType, which strict readers reject.
                            if (valueRaw == null)
                                return new Cell();

                            if (pInfo.Info.PropertyType == typeof(DateTime)
                                ||
                                pInfo.Info.PropertyType == typeof(DateTime?))
                                return new Cell()
                                {
                                    CellValue = new CellValue(((DateTime)valueRaw)
                                    .ToOADate().ToString(CultureInfo.InvariantCulture)),
                                    DataType = new EnumValue<CellValues>(CellValues.Number),
                                    StyleIndex = 1
                                };

                            if (valueRaw is bool b)
                                return new Cell()
                                {
                                    CellValue = new CellValue(b ? "1" : "0"),
                                    DataType = new EnumValue<CellValues>(CellValues.Boolean),
                                    StyleIndex = 0
                                };

                            CellValues cellType = pInfo.Info.PropertyType.GetOpenXmlType();
                            string cellText = cellType == CellValues.Number
                                ? Convert.ToString(valueRaw, CultureInfo.InvariantCulture)
                                : valueRaw.ToString();
                            return new Cell()
                            {
                                CellValue = new CellValue(cellText),
                                DataType = new EnumValue<CellValues>(cellType),
                                StyleIndex = 0
                            };

                        }
                        #region data / filling cells (columns) within current row
                        sheetData.Append(new Row(properties
                            .Select(pInfo => GetCell(pInfo))));
                        #endregion


                    }

                }

                #endregion
                #region finalizing
                spreadsheetDocument.Dispose();

                spreadsheetDocument = null;
                try
                {
                    using (var inStream = File.OpenRead(tempPath))
                    {
                        inStream.CopyTo(outStream, 32000);
                        outStream.Flush();
                        inStream.Close();
                    }
                    File.Delete(tempPath);
                }
                catch { }
                #endregion
            }
            catch
            {
                throw;
            }
        }



        #endregion


        #region read excel

        /// <summary>
        /// Reads an excel document and returns multiple excel sheets in the form of dictionary of dynamic collections, where the dictionary
        /// keys represent the sheet name and the dynamic list associated to the sheet name represent the data in a dynamic (ExpandoObject) form
        /// </summary>
        /// <remarks>
        /// Each sheet is read the way <see cref="ParseExcelSheet(Stream, string, bool)"/> reads one sheet.
        /// </remarks>
        /// <param name="inStream">input stream to the excel document</param>
        /// <param name="noHeaders">true when the first row of each sheet is data. The keys are then
        /// column_0, column_1 and so on.</param>
        /// <returns>dictionary of dynamic collections, where the dictionary
        /// keys represent the sheet name and the dynamic list associated to the sheet name represent the data in a dynamic (ExpandoObject) form</returns>
        /// <exception cref="InvalidDataException">A header row has the same header in two columns.</exception>
        public static Dictionary<string, List<dynamic>> ParseExcel(
            this System.IO.Stream inStream, bool noHeaders = false)
        {
            using (SpreadsheetDocument doc = SpreadsheetDocument.Open(inStream, false))
            {
                var excelSheets = doc?.WorkbookPart?.Workbook?
                        .Descendants<Sheet>();
                WorkbookPart workbookPart = doc.WorkbookPart;
                Dictionary<string, SheetData> sheets = excelSheets.ToDictionary(
                    key => key.Name?.ToString(), value =>
                    ((WorksheetPart)workbookPart.GetPartById(value.Id))
                        .Worksheet.GetFirstChild<SheetData>());

                Dictionary<string, List<dynamic>> result = new Dictionary<string, List<dynamic>>();

                foreach (var sheet in sheets)
                    result.Add(sheet.Key,
                        ReadDynamicRows(sheet.Value, workbookPart, sheet.Key, noHeaders).ToList());

                return result;
            }
        }


        //public static IEnumerable<dynamic> ParseExcelSheet(
        //    this System.IO.Stream inStream,
        //    string sheetName = null, bool noHeaders = false
        //    ) => ParseExcel(inStream, sheetName, noHeaders);

        /// <summary>
        /// Reads one sheet of an excel document as a sequence of dynamic (ExpandoObject) rows.
        /// </summary>
        /// <remarks>
        /// The first row holds the headers, and each row after it is returned keyed by them.
        /// Spaces before and after a header's text are dropped. A value belongs to the header
        /// that sits above it in the sheet, so a column whose header cell is empty is left out.
        /// Every row has every header as a key, in column order, and a cell the row does not
        /// have reads as null.
        /// </remarks>
        /// <param name="inStream">input stream to the excel document</param>
        /// <param name="sheetName">the sheet to read, matched ignoring case. The first sheet when null.</param>
        /// <param name="noHeaders">true when the first row is data. The keys are then column_0, column_1
        /// and so on, one for each column out to the widest row.</param>
        /// <exception cref="InvalidDataException">The header row has the same header in two columns.</exception>
        public static IEnumerable<dynamic> ParseExcelSheet(
            this System.IO.Stream inStream,
            string sheetName = null, bool noHeaders = false
            )
        {
            using (SpreadsheetDocument doc = SpreadsheetDocument.Open(inStream, false))
            {
                var excelSheets = doc?.WorkbookPart?.Workbook?
                        .Descendants<Sheet>();
                WorkbookPart workbookPart = doc.WorkbookPart;
                Dictionary<string, SheetData> sheets = excelSheets.ToDictionary(
                    key => key.Name?.ToString(), value =>
                    ((WorksheetPart)workbookPart.GetPartById(value.Id))
                        .Worksheet.GetFirstChild<SheetData>());
                var sheet = sheetName is null ?
                    sheets.FirstOrDefault()
                    :
                    sheets.FirstOrDefault(x => x.Key.EqualsIgnoreCase(sheetName));

                foreach (var row in ReadDynamicRows(sheet.Value, workbookPart, sheet.Key, noHeaders))
                    yield return row;
            }
        }

        /// <summary>
        /// Reads one sheet of an excel document as a sequence of <typeparamref name="T"/>.
        /// </summary>
        /// <remarks>
        /// The first row holds the headers. Each property of <typeparamref name="T"/> is filled from
        /// the column whose header has the property's name, ignoring case and any spaces around
        /// the header. Columns whose header matches no property are skipped.
        /// </remarks>
        /// <param name="inStream">input stream to the excel document</param>
        /// <param name="sheetName">the sheet to read, matched ignoring case. The first sheet when null or not found.</param>
        /// <param name="noHeaders">true when the first row is data. The properties are then filled
        /// in their declared order: the first from column A, the second from column B and so on.</param>
        public static IEnumerable<T> ParseExcelSheet<T>(
            this System.IO.Stream inStream,
            string sheetName = null,
            bool noHeaders = false)
        {
            using (SpreadsheetDocument doc = SpreadsheetDocument.Open(inStream, false))
            {
                var excelSheets = doc?.WorkbookPart?.Workbook?
                        .Descendants<Sheet>();
                WorkbookPart workbookPart = doc.WorkbookPart;
                Dictionary<string, SheetData> sheets = excelSheets.ToDictionary(
                    key => key.Name?.ToString(), value =>
                    ((WorksheetPart)workbookPart.GetPartById(value.Id))
                        .Worksheet.GetFirstChild<SheetData>());
                var sheet = sheetName is null ?
                    sheets.FirstOrDefault() :
                    sheets.FirstOrDefault(x => x.Key.EqualsIgnoreCase(sheetName));

                if (sheet.Equals(default(KeyValuePair<string, SheetData>)))
                    sheet = sheets.FirstOrDefault();

                foreach (T row in ReadTypedRows<T>(sheet.Value, workbookPart, noHeaders))
                    yield return row;
            }
        }


        public static List<T> ParseExcelDepricated<T>(
            this System.IO.Stream inStream, string sheetName = null)
        {
            using (SpreadsheetDocument doc = SpreadsheetDocument.Open(inStream, false))
            {
                WorkbookPart workbookPart = doc.WorkbookPart;
                var sheetId = doc?.WorkbookPart?.Workbook?
                        .Descendants<Sheet>().FirstOrDefault(x =>
                    string.IsNullOrWhiteSpace(sheetName)
                    || sheetName.EqualsIgnoreCase(x.Name))?.Id;

                if (sheetId == null) return Enumerable.Empty<T>().ToList();
                var sheet = ((WorksheetPart)workbookPart.GetPartById(sheetId))?.Worksheet?.GetFirstChild<SheetData>();

                return ReadTypedRows<T>(sheet, workbookPart, noHeaders: false).ToList();
            }
        }


        #region rows and columns

        // Yields the cells of a row together with the zero-based column each one sits in.
        // The column comes from the cell's reference (r="C5"). A cell without a reference sits
        // right after the cell before it: files written by WriteExcel carry no references at
        // all, so in those a cell's column is its position in the row.
        // Every reader goes through this, for the header row as well as for the data rows, so
        // that a value is always matched to the header in its own column.
        private static IEnumerable<(int Column, Cell Cell)> GetCellsWithColumn(this Row row)
        {
            int column = -1;
            foreach (Cell cell in row.Elements<Cell>())
            {
                int? fromReference = cell.GetCellColIndex();
                column = fromReference > 0 ? fromReference.Value - 1 : column + 1;
                yield return (column, cell);
            }
        }

        // Turns a zero-based column back into its letters, for messages: 0 is A, 26 is AA.
        private static string GetColumnLetters(int column)
        {
            string letters = string.Empty;
            for (int n = column + 1; n > 0; n = (n - 1) / 26)
                letters = (char)('A' + (n - 1) % 26) + letters;
            return letters;
        }

        // Works out the key each column of a sheet is returned under: zero-based column to key.
        // With headers, a column gets a key only when its cell in the first row has text, and
        // the key is that text without the spaces around it. A column whose header cell is
        // empty, holds only spaces, or is not in the file at all, gets none, and the data
        // under it is left out.
        // Without headers, every column gets the key column_N, out to the last column that
        // holds a value in any row.
        private static Dictionary<int, string> GetColumnKeys(
            SheetData sheetData, WorkbookPart workbookPart, string sheetName, bool noHeaders)
        {
            var keyOfColumn = new Dictionary<int, string>();

            if (noHeaders)
            {
                // Cells that only carry formatting don't count, or a stray styled cell far
                // to the right would add a key for every column up to it.
                int width = sheetData.Elements<Row>()
                    .SelectMany(row => row.GetCellsWithColumn())
                    .Where(x => x.Cell.CellValue != null || x.Cell.InlineString != null)
                    .Select(x => x.Column + 1)
                    .DefaultIfEmpty(0)
                    .Max();
                for (int column = 0; column < width; column++)
                    keyOfColumn[column] = $"column_{column}";
                return keyOfColumn;
            }

            Row headerRow = sheetData.Elements<Row>().FirstOrDefault();
            if (headerRow == null) return keyOfColumn;

            var columnOfHeader = new Dictionary<string, int>();
            foreach (var (column, cell) in headerRow.GetCellsWithColumn())
            {
                // Spaces around a header are dropped. They cannot be seen in Excel, and a key
                // that ends in one cannot be reached through dynamic.
                string header = cell.GetText(workbookPart)?.Trim();
                if (string.IsNullOrEmpty(header)) continue;

                // Rows are keyed by header, so a repeated header would leave one of its two
                // columns with nowhere to go.
                if (columnOfHeader.TryGetValue(header, out int firstColumn))
                    throw new InvalidDataException(
                        $"Sheet '{sheetName}' has the header '{header}' in both column "
                        + $"{GetColumnLetters(firstColumn)} and column {GetColumnLetters(column)}. "
                        + "Rows are returned keyed by header, so each header can appear only once.");

                columnOfHeader[header] = column;
                keyOfColumn[column] = header;
            }
            return keyOfColumn;
        }

        // Reads the rows of one sheet as ExpandoObjects.
        private static IEnumerable<dynamic> ReadDynamicRows(
            SheetData sheetData, WorkbookPart workbookPart, string sheetName, bool noHeaders)
        {
            if (sheetData == null) yield break;

            Dictionary<int, string> keyOfColumn = GetColumnKeys(sheetData, workbookPart, sheetName, noHeaders);
            if (keyOfColumn.Count < 1) yield break;
            string[] keys = keyOfColumn.OrderBy(x => x.Key).Select(x => x.Value).ToArray();

            foreach (Row row in sheetData.Elements<Row>().Skip(noHeaders ? 0 : 1))
            {
                ExpandoObject d = new ExpandoObject();
                var values = (IDictionary<string, object>)d;

                // Every row starts with every key, in column order. A row only has cells for
                // the columns that hold something, so without this a row that ends early would
                // come back with keys missing, and reading one of them through dynamic throws.
                foreach (string key in keys)
                    values[key] = null;

                foreach (var (column, cell) in row.GetCellsWithColumn())
                {
                    // no header above this cell
                    if (!keyOfColumn.TryGetValue(column, out string key)) continue;

                    try
                    {
                        values[key] = cell.GetObject(workbookPart);
                    }
                    catch { }
                }
                yield return d;
            }
        }

        // Works out the property each column of a sheet fills: zero-based column to property,
        // or to null for a column whose header matches no property.
        private static Dictionary<int, PropertyInfo> GetColumnProperties<T>(
            SheetData sheetData, WorkbookPart workbookPart, bool noHeaders)
        {
            var properties = typeof(T).GetCachedProperties();
            var propertyOfColumn = new Dictionary<int, PropertyInfo>();

            if (noHeaders)
            {
                for (int column = 0; column < properties.Length; column++)
                    propertyOfColumn[column] = properties[column].Info;
                return propertyOfColumn;
            }

            Row headerRow = sheetData.Elements<Row>().FirstOrDefault();
            if (headerRow == null) return propertyOfColumn;

            foreach (var (column, cell) in headerRow.GetCellsWithColumn())
            {
                string header = cell.GetText(workbookPart)?.Trim().ToUpperInvariant();
                propertyOfColumn[column] = properties
                    .FirstOrDefault(p => p.Name.ToUpperInvariant() == header).Info;
            }
            return propertyOfColumn;
        }

        // Reads the rows of one sheet as instances of T.
        private static IEnumerable<T> ReadTypedRows<T>(
            SheetData sheetData, WorkbookPart workbookPart, bool noHeaders)
        {
            if (sheetData == null) yield break;

            Dictionary<int, PropertyInfo> propertyOfColumn =
                GetColumnProperties<T>(sheetData, workbookPart, noHeaders);
            if (propertyOfColumn.Count < 1) yield break;

            foreach (Row row in sheetData.Elements<Row>().Skip(noHeaders ? 0 : 1))
            {
                T d = Activator.CreateInstance<T>();

                foreach (var (column, cell) in row.GetCellsWithColumn())
                {
                    if (!propertyOfColumn.TryGetValue(column, out PropertyInfo pInfo)
                        || pInfo is null) continue;

                    try
                    {
                        var value = cell.GetObject(workbookPart);
                        if (value == null)
                        {
                            pInfo.SetValue(d, pInfo.PropertyType.GetDefault());
                            continue;
                        }
                        pInfo.SetValue(d, value.ConvertTo(pInfo.PropertyType));
                    }
                    catch { }
                }
                yield return d;
            }
        }

        #endregion


        #region extract info
        private static string ResolveSharedString(WorkbookPart workbookPart, string indexText)
        {
            var sst = workbookPart?.SharedStringTablePart?.SharedStringTable;
            if (sst == null) return indexText;
            if (!int.TryParse(indexText, out int idx)) return indexText;
            if (idx < 0 || idx >= sst.ChildElements.Count) return indexText;
            return sst.ChildElements[idx].InnerText;
        }

        // Resolves a custom format code (numFmtId >= 164) from the workbook's <numFmts>.
        private static string GetCustomFormatCode(WorkbookPart workbookPart, uint formatId)
        {
            var numFmts = workbookPart?.WorkbookStylesPart?.Stylesheet?.NumberingFormats;
            if (numFmts == null) return null;
            foreach (var nf in numFmts.OfType<NumberingFormat>())
            {
                if (nf.NumberFormatId?.Value == formatId)
                    return nf.FormatCode?.Value;
            }
            return null;
        }

        // Strips bracketed sections ([Red], [$-409], etc.) and quoted/escaped literals from a
        // format code so we can inspect only its semantic placeholders.
        private static string StripFormatCodeLiterals(string formatCode)
        {
            if (string.IsNullOrEmpty(formatCode)) return string.Empty;
            var sb = new System.Text.StringBuilder(formatCode.Length);
            bool inBracket = false, inQuote = false;
            for (int i = 0; i < formatCode.Length; i++)
            {
                char c = formatCode[i];
                if (inBracket) { if (c == ']') inBracket = false; continue; }
                if (inQuote) { if (c == '"') inQuote = false; continue; }
                if (c == '[') { inBracket = true; continue; }
                if (c == '"') { inQuote = true; continue; }
                if (c == '\\' && i + 1 < formatCode.Length) { i++; continue; }
                sb.Append(c);
            }
            return sb.ToString();
        }

        private enum FormatCategory { Unknown, DateTime, Decimal, Integer }

        // Heuristic classifier for a custom format code. y/d/h/s are unambiguous
        // date/time markers; m alone is ambiguous (month vs minute) so we don't rely on it.
        // After date detection, presence of a decimal point with digit placeholders or '%'
        // implies a decimal format; otherwise placeholder-only formats (0, #, ?) are integer.
        private static FormatCategory ClassifyFormatCode(string formatCode)
        {
            string stripped = StripFormatCodeLiterals(formatCode).ToLowerInvariant();
            if (stripped.Length == 0) return FormatCategory.Unknown;
            if (stripped.IndexOfAny(new[] { 'y', 'd', 'h', 's' }) >= 0)
                return FormatCategory.DateTime;

            bool hasDigitPlaceholder = false;
            bool hasFraction = false;
            foreach (char c in stripped)
            {
                if (c == '0' || c == '#' || c == '?') hasDigitPlaceholder = true;
                if (c == '.' || c == '%' || c == 'e') hasFraction = true;
            }
            if (!hasDigitPlaceholder) return FormatCategory.Unknown;
            return hasFraction ? FormatCategory.Decimal : FormatCategory.Integer;
        }

        private static FormatCategory ResolveFormatCategory(WorkbookPart workbookPart, uint formatId)
        {
            if (DateTimeFormatIds.Contains(formatId)) return FormatCategory.DateTime;
            if (IntFormatIds.Contains(formatId)) return FormatCategory.Integer;
            if (DecimalFormatIds.Contains(formatId)) return FormatCategory.Decimal;
            // Fall back to inspecting the workbook's custom format definition.
            return ClassifyFormatCode(GetCustomFormatCode(workbookPart, formatId));
        }

        private static string GetText(this Cell cell, WorkbookPart workbookPart)
        {
            if (cell == null) return null;

            // InlineString: value is in <is><t>...</t></is>, not in <v>
            if (cell.DataType?.Value == CellValues.InlineString)
                return cell.InlineString?.Text?.Text ?? cell.InlineString?.InnerText ?? string.Empty;

            string raw = cell.CellValue?.Text ?? cell.InnerText;
            if (string.IsNullOrEmpty(raw)) return raw ?? string.Empty;

            if (cell.DataType?.Value == CellValues.SharedString)
                return ResolveSharedString(workbookPart, raw);

            return raw;
        }

        // Resolves the FormatCategory for a cell's StyleIndex (if any).
        // Returns Unknown when the cell has no style or the style points at no recognizable format.
        private static FormatCategory GetCellFormatCategory(this Cell cell, WorkbookPart workbookPart)
        {
            int? styleIndex = (int?)cell?.StyleIndex?.Value;
            if (styleIndex == null) return FormatCategory.Unknown;

            var cellFormats = workbookPart?.WorkbookStylesPart?.Stylesheet?.CellFormats;
            if (cellFormats == null || styleIndex >= cellFormats.ChildElements.Count)
                return FormatCategory.Unknown;

            CellFormat cellFormat = (CellFormat)cellFormats.ElementAt((int)styleIndex);
            uint? formatId = cellFormat?.NumberFormatId?.Value;
            if (formatId == null) return FormatCategory.Unknown;

            return ResolveFormatCategory(workbookPart, formatId.Value);
        }

        private static object CoerceByFormat(string raw, FormatCategory category)
        {
            if (string.IsNullOrEmpty(raw)) return null;
            switch (category)
            {
                case FormatCategory.DateTime
                    when double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out double oaDate):
                    return DateTime.FromOADate(oaDate);
                case FormatCategory.Decimal
                    when decimal.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal d):
                    return d;
                case FormatCategory.Integer
                    when int.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out int i):
                    return i;
                // Format said integer but the value carries a fractional part — fall back to
                // decimal rather than dropping precision and returning the raw string.
                case FormatCategory.Integer
                    when decimal.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal di):
                    return di;
                default:
                    return null;
            }
        }

        // For Number-typed cells we know the cell is numeric. If the style didn't yield a
        // category (e.g. format 0/General, or no style at all), still parse the value
        // as a number rather than returning a bare string.
        private static object ParseNumericFallback(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return null;
            if (int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int i))
                return i;
            if (decimal.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal d))
                return d;
            return null;
        }

        private static object GetObject(this Cell cell, WorkbookPart workbookPart)
        {
            if (cell == null) return null;
            if (cell.DataType != null)
            {
                var cellType = cell.DataType.Value;
                if (cellType == CellValues.SharedString)
                {
                    string raw = cell.CellValue?.InnerText ?? cell.CellValue?.Text;
                    if (string.IsNullOrEmpty(raw)) return null;
                    return ResolveSharedString(workbookPart, raw);
                }
                if (cellType == CellValues.InlineString)
                {
                    return cell.InlineString?.Text?.Text ?? cell.InlineString?.InnerText;
                }
                if (cellType == CellValues.Boolean)
                {
                    // Excel encodes TRUE as "1" and FALSE as "0".
                    return cell.CellValue?.InnerText == "1";
                }

                // Numeric-typed cells (t="n") may still carry a date/decimal/int style — e.g. openpyxl
                // writes <c t="n" s="1"><v>46023</v></c> with style 1 pointing at a custom date format.
                // If no style yields a category, the cell is still numeric — return int/decimal
                // rather than a bare string so dynamic consumers see the value's real type.
                string numericRaw = cell.CellValue?.InnerText ?? cell.CellValue?.Text;
                var numericCategory = cell.GetCellFormatCategory(workbookPart);
                return CoerceByFormat(numericRaw, numericCategory)
                    ?? ParseNumericFallback(numericRaw)
                    ?? numericRaw;
            }

            // Untyped cell: rely on the style for hints, otherwise return the raw text.
            string rawText = cell.CellValue?.Text;
            var category = cell.GetCellFormatCategory(workbookPart);
            return CoerceByFormat(rawText, category) ?? rawText;
        }



        /// <summary>
        /// Extract column index from cell reference.
        /// edited from http://stackoverflow.com/questions/848147/how-to-convert-excel-sheet-column-names-into-numbers
        /// </summary>
        /// <param name="cell"></param>
        /// <returns>Cell column index</returns>
        /// 
        private static int? GetCellColIndex(this Cell cell)
            => cell?.CellReference?.Value?.ExtractAlphabet()?.ToUpper()?.
               Aggregate(0, (i, n) => 26 * i + n - 'A' + 1);



        #endregion

        #endregion



    }
}
