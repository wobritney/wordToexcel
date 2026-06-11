namespace WordToExcel.Models
{
    public class TitleNode
    {
        public int Level { get; set; }
        public string Title { get; set; } = string.Empty;
        public string Content { get; set; } = string.Empty;
        public List<TitleNode> Children { get; set; } = new List<TitleNode>();
        public TitleNode? Parent { get; set; }
    }

    public class ParsedResult
    {
        public string DocumentName { get; set; } = string.Empty;
        public List<TitleNode> TitleTree { get; set; } = new List<TitleNode>();
        public List<ExcelRow> ExcelRows { get; set; } = new List<ExcelRow>();
        public ExportData ExportData { get; set; } = new ExportData();
    }

    /// <summary>
    /// 旧的扁平行格式，保留兼容
    /// </summary>
    public class ExcelRow
    {
        public string Level1 { get; set; } = string.Empty;
        public string Level2 { get; set; } = string.Empty;
        public string Level3 { get; set; } = string.Empty;
        public string Level4 { get; set; } = string.Empty;
        public string Level5 { get; set; } = string.Empty;
        public string Level6 { get; set; } = string.Empty;
        public string Content { get; set; } = string.Empty;
    }

    /// <summary>
    /// 导出数据：支持动态列和合并单元格
    /// </summary>
    public class ExportData
    {
        /// <summary>
        /// 父级标题列名，如 ["一级标题", "二级标题"]
        /// </summary>
        public List<string> ParentHeaders { get; set; } = new List<string>();

        /// <summary>
        /// 最后一级标题名作为动态列名，如 ["名称", "编号", "规格"]
        /// </summary>
        public List<string> DynamicHeaders { get; set; } = new List<string>();

        /// <summary>
        /// 数据行
        /// </summary>
        public List<ExportRow> Rows { get; set; } = new List<ExportRow>();
    }

    /// <summary>
    /// 导出行：父级标题值 + 动态列值
    /// </summary>
    public class ExportRow
    {
        /// <summary>
        /// 父级标题值，与 ParentHeaders 一一对应
        /// </summary>
        public List<string> ParentValues { get; set; } = new List<string>();

        /// <summary>
        /// 动态列值，Key 为列名（即最后一级标题名），Value 为内容
        /// </summary>
        public Dictionary<string, string> DynamicValues { get; set; } = new Dictionary<string, string>();
    }
}