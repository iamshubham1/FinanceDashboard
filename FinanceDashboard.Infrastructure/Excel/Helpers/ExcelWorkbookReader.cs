
using System;
using System.Runtime.InteropServices;
using ExcelInterop = Microsoft.Office.Interop.Excel;

namespace FinanceDashboard.Infrastructure.Excel.Helpers
{
    public sealed class ExcelWorkbookReader
    {
        private readonly Func<ExcelInterop.Workbook> _workbookProvider;

        public ExcelWorkbookReader(Func<ExcelInterop.Workbook> workbookProvider)
        {
            _workbookProvider = workbookProvider
                ?? throw new ArgumentNullException(
                    nameof(workbookProvider));
        }

        public object[,] ReadUsedRange(string sheetName)
        {
            ExcelInterop.Workbook workbook = _workbookProvider();

            if (workbook == null)
                throw new InvalidOperationException(
                    "No active Excel workbook found.");

            ExcelInterop.Sheets? worksheets = null;
            ExcelInterop.Worksheet? worksheet = null;
            ExcelInterop.Range? usedRange = null;

            try
            {
                worksheets = workbook.Worksheets;
                worksheet = worksheets[sheetName] as ExcelInterop.Worksheet;

                if (worksheet == null)
                    throw new InvalidOperationException(
                        $"Worksheet '{sheetName}' not found.");

                usedRange = worksheet.UsedRange;

                object rawData = usedRange.Value2;

                if (rawData == null)
                    return new object[0, 0];

                if (!(rawData is object[,] values))
                {
                    var singleCell = new object[1, 1];
                    singleCell[0, 0] = rawData;
                    return singleCell;
                }

                int rowCount =
                    values.GetUpperBound(0) -
                    values.GetLowerBound(0) + 1;

                int columnCount =
                    values.GetUpperBound(1) -
                    values.GetLowerBound(1) + 1;

                var result =
                    new object[rowCount, columnCount];

                for (int row = 0; row < rowCount; row++)
                    for (int column = 0; column < columnCount; column++)
                        result[row, column] = values[values.GetLowerBound(0) + row, values.GetLowerBound(1) + column];

                return result;
            }
            finally
            {
                if (usedRange != null)
                    Marshal.ReleaseComObject(usedRange);

                if (worksheet != null)
                    Marshal.ReleaseComObject(worksheet);

                if (worksheets != null)
                    Marshal.ReleaseComObject(worksheets);
            }
        }
    }
}
