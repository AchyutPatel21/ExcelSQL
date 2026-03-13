using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using ClosedXML.Excel;
using Newtonsoft.Json;

namespace ExcelHighlight
{
    public class ExcelHelper
    {
        public static List<HighlightUpdate> GetHighlightedRows(string filePath, string whereFields)
        {
            var result = new List<HighlightUpdate>();
            var identifiers = whereFields.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                                       .Select(s => s.Trim())
                                       .ToList();

            using (var wb = new XLWorkbook(filePath))
            {
                var ws = wb.Worksheet(1);

                var firstRow = ws.FirstRowUsed();
                int lastRow = ws.LastRowUsed().RowNumber();
                int lastCol = ws.LastColumnUsed().ColumnNumber();

                // Map identifier names to column indices
                var identifierMap = new Dictionary<string, int>();
                foreach (var id in identifiers)
                {
                    var cell = firstRow.Cells().FirstOrDefault(c => c.GetString().Equals(id, StringComparison.OrdinalIgnoreCase));
                    if (cell != null)
                    {
                        identifierMap[id] = cell.Address.ColumnNumber;
                    }
                }

                if (identifierMap.Count == 0 && identifiers.Count > 0)
                {
                    // Optionally handle error if no identifiers were found
                    return result;
                }

                for (int row = 2; row <= lastRow; row++)
                {
                    var rowResult = new HighlightUpdate();

                    // Extract identifier values
                    foreach (var kvp in identifierMap)
                    {
                        rowResult.Identifiers[kvp.Key] = ws.Cell(row, kvp.Value).GetString();
                    }

                    for (int col = 1; col <= lastCol; col++)
                    {
                        // Skip identifier columns
                        if (identifierMap.Values.Contains(col)) continue;

                        var header = ws.Cell(1, col).GetString();
                        var cell = ws.Cell(row, col);
                        var bg = cell.Style.Fill.BackgroundColor;

                        bool isHighlighted =
                            bg.Color != System.Drawing.Color.Empty &&
                            bg.Color != System.Drawing.Color.Transparent &&
                            bg.Color.ToArgb() != System.Drawing.Color.White.ToArgb();

                        if (isHighlighted)
                        {
                            rowResult.Updates.Add(new ColumnChange
                            {
                                Column = header,
                                Value = cell.GetString()
                            });
                        }
                    }

                    if (rowResult.Updates.Count > 0)
                        result.Add(rowResult);
                }
            }

            return result;
        }

        public static string GetHighlightedRowsAsJson(string filePath, string whereFields)
        {
            var data = GetHighlightedRows(filePath, whereFields);
            return JsonConvert.SerializeObject(data);
        }
    }

}
