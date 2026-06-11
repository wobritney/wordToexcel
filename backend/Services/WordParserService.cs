using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text;
using WordToExcel.Models;

namespace WordToExcel.Services
{
    public interface IWordParserService
    {
        Task<ParsedResult> ParseWordDocumentAsync(Stream stream, string fileName);
    }

    public class WordParserService : IWordParserService
    {
        public async Task<ParsedResult> ParseWordDocumentAsync(Stream stream, string fileName)
        {
            var result = new ParsedResult
            {
                DocumentName = fileName,
                TitleTree = new List<TitleNode>(),
                ExcelRows = new List<ExcelRow>()
            };

            using (var document = WordprocessingDocument.Open(stream, false))
            {
                var mainPart = document.MainDocumentPart;
                var body = mainPart.Document.Body;
                var paragraphs = body.Elements<Paragraph>();

                // 构建样式映射表：样式ID -> 标题级别
                var styleToLevel = BuildStyleMapping(mainPart);

                var titleStack = new Stack<TitleNode>();
                var currentContent = new StringBuilder();
                TitleNode? currentTitle = null;

                foreach (var paragraph in paragraphs)
                {
                    var paragraphText = GetParagraphText(paragraph);
                    if (string.IsNullOrEmpty(paragraphText) && !paragraph.Elements<ParagraphProperties>().Any())
                        continue;

                    var paragraphProperties = paragraph.Elements<ParagraphProperties>().FirstOrDefault();
                    var headingLevel = GetHeadingLevel(paragraphProperties, styleToLevel);

                    if (headingLevel > 0 && !string.IsNullOrEmpty(paragraphText))
                    {
                        // 遇到标题，先保存上一个标题的内容
                        if (currentTitle != null && currentContent.Length > 0)
                        {
                            currentTitle.Content = currentContent.ToString().Trim();
                            currentContent.Clear();
                        }

                        // 弹出栈中级别 >= 当前级别的节点
                        while (titleStack.Count >= headingLevel)
                        {
                            titleStack.Pop();
                        }

                        var newTitle = new TitleNode
                        {
                            Level = headingLevel,
                            Title = paragraphText,
                            Parent = titleStack.Count > 0 ? titleStack.Peek() : null
                        };

                        if (titleStack.Count > 0)
                        {
                            titleStack.Peek().Children.Add(newTitle);
                        }
                        else
                        {
                            result.TitleTree.Add(newTitle);
                        }

                        titleStack.Push(newTitle);
                        currentTitle = newTitle;
                    }
                    else
                    {
                        // 非标题内容，追加到当前内容
                        if (!string.IsNullOrEmpty(paragraphText))
                        {
                            currentContent.AppendLine(paragraphText);
                        }
                    }
                }

                // 保存最后一个标题的内容
                if (currentTitle != null && currentContent.Length > 0)
                {
                    currentTitle.Content = currentContent.ToString().Trim();
                }
            }

            result.ExcelRows = ConvertToExcelRows(result.TitleTree);
            result.ExportData = BuildExportData(result.TitleTree);

            return await Task.FromResult(result);
        }

        /// <summary>
        /// 构建样式ID到标题级别的映射表，支持中英文样式名
        /// </summary>
        private Dictionary<string, int> BuildStyleMapping(MainDocumentPart mainPart)
        {
            var mapping = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            // 英文样式ID：Heading1 ~ Heading9
            for (int i = 1; i <= 9; i++)
            {
                mapping[$"Heading{i}"] = i;
                mapping[$"heading {i}"] = i; // 有些文档用小写+空格
            }

            // 中文样式ID：标题1 ~ 标题9
            for (int i = 1; i <= 9; i++)
            {
                mapping[$"标题{i}"] = i;
                mapping[$"标题 {i}"] = i;
            }

            // 从文档的样式表中读取，查找所有基于标题样式的自定义样式
            try
            {
                var stylesPart = mainPart.StyleDefinitionsPart;
                if (stylesPart != null)
                {
                    var styles = stylesPart.Styles;
                    if (styles != null)
                    {
                        foreach (var style in styles.Elements<Style>())
                        {
                            if (style.Type != null && style.Type.Value == StyleValues.Paragraph)
                            {
                                var styleId = style.StyleId?.Value;
                                if (string.IsNullOrEmpty(styleId))
                                    continue;

                                // 检查样式的基于样式（BasedOn）
                                var basedOn = style.BasedOn?.Val?.Value;
                                if (!string.IsNullOrEmpty(basedOn))
                                {
                                    // 如果基于某个已知的标题样式，继承其级别
                                    foreach (var kvp in mapping)
                                    {
                                        if (string.Equals(basedOn, kvp.Key, StringComparison.OrdinalIgnoreCase))
                                        {
                                            if (!mapping.ContainsKey(styleId))
                                            {
                                                mapping[styleId] = kvp.Value;
                                            }
                                            break;
                                        }
                                    }
                                }

                                // 检查样式名称中是否包含标题关键词
                                var styleNameElement = style.Elements<DocumentFormat.OpenXml.Wordprocessing.StyleName>().FirstOrDefault();
                                var name = styleNameElement?.Val?.Value;
                                if (!string.IsNullOrEmpty(name))
                                {
                                    var level = ParseLevelFromStyleName(name);
                                    if (level > 0 && !mapping.ContainsKey(styleId))
                                    {
                                        mapping[styleId] = level;
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch
            {
                // 样式表读取失败不影响主流程
            }

            return mapping;
        }

        /// <summary>
        /// 从样式名称中解析标题级别
        /// </summary>
        private int ParseLevelFromStyleName(string styleName)
        {
            // 匹配 "heading 1", "Heading 2", "标题 1", "标题1" 等格式
            var patterns = new[] { "heading", "标题", "title" };
            foreach (var pattern in patterns)
            {
                var idx = styleName.IndexOf(pattern, StringComparison.OrdinalIgnoreCase);
                if (idx >= 0)
                {
                    var remainder = styleName.Substring(idx + pattern.Length).Trim();
                    if (int.TryParse(remainder, out int level) && level >= 1 && level <= 9)
                    {
                        return level;
                    }
                }
            }
            return 0;
        }

        /// <summary>
        /// 获取段落的标题级别，支持多种识别方式
        /// </summary>
        private int GetHeadingLevel(ParagraphProperties? properties, Dictionary<string, int> styleMapping)
        {
            if (properties == null)
                return 0;

            // 方式1：通过样式ID识别
            var styleId = properties.Elements<ParagraphStyleId>().FirstOrDefault()?.Val?.Value;
            if (!string.IsNullOrEmpty(styleId))
            {
                if (styleMapping.TryGetValue(styleId, out int level))
                {
                    return level;
                }
            }

            // 方式2：通过大纲级别(OutlineLevel)识别
            var outlineLevel = properties.Elements<OutlineLevel>().FirstOrDefault();
            if (outlineLevel != null)
            {
                var val = outlineLevel.Val?.Value;
                if (val != null && val >= 0 && val <= 8)
                {
                    return val.Value + 1; // OutlineLevel 0 = Level 1
                }
            }

            return 0;
        }

        private string GetParagraphText(Paragraph paragraph)
        {
            var text = new StringBuilder();

            foreach (var run in paragraph.Elements<Run>())
            {
                foreach (var textElement in run.Elements<Text>())
                {
                    text.Append(textElement.Text);
                }
            }

            return text.ToString().Trim();
        }

        private List<ExcelRow> ConvertToExcelRows(List<TitleNode> titleTree)
        {
            var rows = new List<ExcelRow>();
            var currentLevels = new string[6];

            foreach (var node in titleTree)
            {
                TraverseTree(node, currentLevels, rows);
            }

            return rows;
        }

        private void TraverseTree(TitleNode node, string[] currentLevels, List<ExcelRow> rows)
        {
            currentLevels[node.Level - 1] = node.Title;

            for (int i = node.Level; i < 6; i++)
            {
                currentLevels[i] = string.Empty;
            }

            // 即使没有内容也输出一行，保留标题结构
            rows.Add(new ExcelRow
            {
                Level1 = currentLevels[0],
                Level2 = currentLevels[1],
                Level3 = currentLevels[2],
                Level4 = currentLevels[3],
                Level5 = currentLevels[4],
                Level6 = currentLevels[5],
                Content = node.Content
            });

            foreach (var child in node.Children)
            {
                TraverseTree(child, (string[])currentLevels.Clone(), rows);
            }
        }

        /// <summary>
        /// 构建导出数据：最后一级标题名作为动态列，同级标题同名合并单元格
        /// </summary>
        private ExportData BuildExportData(List<TitleNode> titleTree)
        {
            var exportData = new ExportData();

            if (titleTree == null || titleTree.Count == 0)
                return exportData;

            // 1. 找到最大深度
            int maxDepth = GetMaxDepth(titleTree);

            if (maxDepth <= 1)
            {
                // 只有一级标题，标题名作为动态列
                exportData.ParentHeaders = new List<string>();
                var dynamicHeaders = new LinkedHashSet<string>();
                foreach (var node in titleTree)
                {
                    dynamicHeaders.Add(node.Title);
                }
                exportData.DynamicHeaders = dynamicHeaders.ToList();

                // 只有一行数据
                var row = new ExportRow();
                foreach (var node in titleTree)
                {
                    row.DynamicValues[node.Title] = node.Content;
                }
                exportData.Rows.Add(row);
                return exportData;
            }

            // 2. 父级标题列名
            var levelNames = new[] { "一级标题", "二级标题", "三级标题", "四级标题", "五级标题", "六级标题" };
            for (int i = 0; i < maxDepth - 1; i++)
            {
                exportData.ParentHeaders.Add(levelNames[i]);
            }

            // 3. 收集所有最后一级标题名（去重，保持顺序）
            var allLeafTitles = new LinkedHashSet<string>();
            CollectLeafTitles(titleTree, maxDepth, allLeafTitles);
            exportData.DynamicHeaders = allLeafTitles.ToList();

            // 4. 按父级路径分组，构建行数据
            // 每个倒数第二级节点对应一行，其子节点（最后一级）的标题名作为列名
            var rows = new List<ExportRow>();
            BuildExportRows(titleTree, maxDepth, new List<string>(), rows);
            exportData.Rows = rows;

            return exportData;
        }

        private int GetMaxDepth(List<TitleNode> nodes)
        {
            if (nodes == null || nodes.Count == 0) return 0;
            int max = 0;
            foreach (var node in nodes)
            {
                int childDepth = GetMaxDepth(node.Children);
                int depth = (childDepth > 0 ? childDepth : node.Level);
                if (depth > max) max = depth;
            }
            return max;
        }

        private void CollectLeafTitles(List<TitleNode> nodes, int maxDepth, LinkedHashSet<string> titles)
        {
            foreach (var node in nodes)
            {
                if (node.Children == null || node.Children.Count == 0)
                {
                    // 叶子节点
                    if (node.Level == maxDepth)
                    {
                        titles.Add(node.Title);
                    }
                    else if (node.Level < maxDepth && !string.IsNullOrEmpty(node.Content))
                    {
                        // 非最深层但有内容的节点，用"内容"作为列名
                        titles.Add("内容");
                    }
                }
                else
                {
                    CollectLeafTitles(node.Children, maxDepth, titles);
                }
            }
        }

        private void BuildExportRows(List<TitleNode> nodes, int maxDepth, List<string> parentPath, List<ExportRow> rows)
        {
            foreach (var node in nodes)
            {
                var currentPath = new List<string>(parentPath) { node.Title };

                if (node.Level == maxDepth - 1 || (node.Level < maxDepth && (node.Children == null || node.Children.Count == 0)))
                {
                    // 这是倒数第二级节点，或者是不够深的叶子节点
                    var row = new ExportRow
                    {
                        ParentValues = currentPath,
                        DynamicValues = new Dictionary<string, string>()
                    };

                    if (node.Children != null && node.Children.Count > 0)
                    {
                        // 填充最后一级标题的内容
                        foreach (var child in node.Children)
                        {
                            row.DynamicValues[child.Title] = child.Content;
                        }
                    }
                    else if (!string.IsNullOrEmpty(node.Content))
                    {
                        row.DynamicValues["内容"] = node.Content;
                    }

                    // 补齐父级路径长度
                    while (row.ParentValues.Count < maxDepth - 1)
                    {
                        row.ParentValues.Add("");
                    }

                    rows.Add(row);
                }
                else if (node.Children != null && node.Children.Count > 0)
                {
                    BuildExportRows(node.Children, maxDepth, currentPath, rows);
                }
            }
        }
    }

    /// <summary>
    /// 保持插入顺序的去重集合
    /// </summary>
    public class LinkedHashSet<T>
    {
        private readonly HashSet<T> _set = new HashSet<T>();
        private readonly List<T> _list = new List<T>();

        public void Add(T item)
        {
            if (_set.Add(item))
            {
                _list.Add(item);
            }
        }

        public List<T> ToList() => new List<T>(_list);
    }
}