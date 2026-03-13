using System.Collections.Generic;

namespace ExcelHighlight
{
    public class HighlightUpdate
    {
        public Dictionary<string, string> Identifiers { get; set; } = new Dictionary<string, string>();
        public List<ColumnChange> Updates { get; set; } = new List<ColumnChange>();
    }

    public class ColumnChange
    {
        public string Column { get; set; }
        public string Value { get; set; }
    }
}
