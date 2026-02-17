using System.IO;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace WordReportGenerator;

/// <summary>
/// Reads placeholder tokens from a Word template and generates a filled document.
/// Simple placeholders use [PlaceholderName]; table placeholders use [Table:TableName].
/// </summary>
public static partial class TemplateService
{
    [GeneratedRegex(@"\[([^\[\]]+)\]")]
    private static partial Regex PlaceholderPattern();

    /// <summary>
    /// Opens a .docx file and extracts all unique placeholder names (text inside square brackets).
    /// </summary>
    public static List<string> ExtractPlaceholders(string templatePath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(templatePath);

        using var doc = WordprocessingDocument.Open(templatePath, false);
        var body = doc.MainDocumentPart?.Document.Body
            ?? throw new InvalidOperationException("The document has no body.");

        var placeholders = new HashSet<string>(StringComparer.Ordinal);

        // Placeholders may be split across multiple runs due to Word formatting.
        // We need to reconstruct the text per paragraph, find placeholders, then map
        // them back to runs so replacement preserves formatting.
        foreach (var paragraph in body.Descendants<Paragraph>())
        {
            var fullText = string.Concat(paragraph.Descendants<Run>()
                .SelectMany(r => r.Descendants<Text>())
                .Select(t => t.Text));

            foreach (Match match in PlaceholderPattern().Matches(fullText))
            {
                placeholders.Add(match.Value); // e.g. "[CustomerName]" or "[Table:Items]"
            }
        }

        // Also scan headers and footers
        foreach (var headerPart in doc.MainDocumentPart.HeaderParts)
        {
            ScanElementForPlaceholders(headerPart.Header, placeholders);
        }

        foreach (var footerPart in doc.MainDocumentPart.FooterParts)
        {
            ScanElementForPlaceholders(footerPart.Footer, placeholders);
        }

        return [.. placeholders.OrderBy(p => p, StringComparer.OrdinalIgnoreCase)];
    }

    /// <summary>
    /// Creates a copy of the template and replaces all placeholders with the supplied values,
    /// preserving the original formatting of the first run that contained each placeholder.
    /// Table placeholders are replaced with actual Word tables.
    /// </summary>
    public static string GenerateDocument(string templatePath, IReadOnlyList<PlaceholderEntry> entries)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(templatePath);
        ArgumentNullException.ThrowIfNull(entries);

        var directory = Path.GetDirectoryName(templatePath) ?? ".";
        var baseName = Path.GetFileNameWithoutExtension(templatePath);
        var timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
        var outputPath = Path.Combine(directory, $"{baseName}_{timestamp}.docx");

        File.Copy(templatePath, outputPath, overwrite: true);

        using var doc = WordprocessingDocument.Open(outputPath, true);
        var body = doc.MainDocumentPart?.Document.Body
            ?? throw new InvalidOperationException("The document has no body.");

        var textReplacements = entries
            .Where(e => !e.IsTable)
            .ToDictionary(e => e.Name, e => e.Value);

        var tableEntries = entries
            .Where(e => e.IsTable)
            .ToDictionary(e => e.Name, e => e);

        // Replace table placeholders first (they remove entire paragraphs)
        ReplaceTablePlaceholdersInElement(body, tableEntries);

        // Replace simple text placeholders in main body
        ReplacePlaceholdersInElement(body, textReplacements);

        // Replace in headers
        foreach (var headerPart in doc.MainDocumentPart!.HeaderParts)
        {
            ReplacePlaceholdersInElement(headerPart.Header, textReplacements);
            headerPart.Header.Save();
        }

        // Replace in footers
        foreach (var footerPart in doc.MainDocumentPart.FooterParts)
        {
            ReplacePlaceholdersInElement(footerPart.Footer, textReplacements);
            footerPart.Footer.Save();
        }

        doc.MainDocumentPart.Document.Save();

        return outputPath;
    }

    private static void ScanElementForPlaceholders(
        OpenXmlElement element,
        HashSet<string> placeholders)
    {
        foreach (var paragraph in element.Descendants<Paragraph>())
        {
            var fullText = string.Concat(paragraph.Descendants<Run>()
                .SelectMany(r => r.Descendants<Text>())
                .Select(t => t.Text));

            foreach (Match match in PlaceholderPattern().Matches(fullText))
            {
                placeholders.Add(match.Value);
            }
        }
    }

    /// <summary>
    /// Finds paragraphs containing [Table:xxx] placeholders and replaces them
    /// with actual Word tables using the data from the entry.
    /// </summary>
    private static void ReplaceTablePlaceholdersInElement(
        OpenXmlElement element,
        Dictionary<string, PlaceholderEntry> tableEntries)
    {
        foreach (var paragraph in element.Descendants<Paragraph>().ToList())
        {
            var runs = paragraph.Descendants<Run>().ToList();
            if (runs.Count == 0) continue;

            var fullText = string.Concat(runs.SelectMany(r => r.Descendants<Text>()).Select(t => t.Text));

            // Check if this paragraph contains exactly one table placeholder
            foreach (var (token, entry) in tableEntries)
            {
                if (!fullText.Contains(token, StringComparison.Ordinal))
                    continue;

                // Capture the run properties from the first run for table cell styling
                var runProps = runs[0].RunProperties?.CloneNode(true) as RunProperties;

                var table = BuildWordTable(entry, runProps);

                // Insert the table right before the placeholder paragraph, then remove the paragraph
                paragraph.InsertBeforeSelf(table);
                paragraph.Remove();
                break; // one table per paragraph
            }
        }
    }

    /// <summary>
    /// Builds a Word table from a <see cref="PlaceholderEntry"/> with table data.
    /// </summary>
    private static Table BuildWordTable(PlaceholderEntry entry, RunProperties? templateRunProps)
    {
        var columns = entry.TableColumns!;
        var rows = entry.TableData!;

        var table = new Table();

        // Table properties: bordered, full-width
        var tblProps = new TableProperties(
            new TableBorders(
                new TopBorder { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new BottomBorder { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new LeftBorder { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new RightBorder { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4, Color = "000000" },
                new InsideVerticalBorder { Val = BorderValues.Single, Size = 4, Color = "000000" }
            ),
            new TableWidth { Type = TableWidthUnitValues.Pct, Width = "5000" } // 100%
        );
        table.AppendChild(tblProps);

        // Header row
        var headerRow = new TableRow();
        foreach (var colName in columns)
        {
            headerRow.AppendChild(CreateCell(colName, templateRunProps, isBold: true, isShaded: true));
        }
        table.AppendChild(headerRow);

        // Data rows
        foreach (var rowData in rows)
        {
            var dataRow = new TableRow();
            foreach (var colName in columns)
            {
                var cellValue = rowData[colName];
                dataRow.AppendChild(CreateCell(cellValue, templateRunProps, isBold: false, isShaded: false));
            }
            table.AppendChild(dataRow);
        }

        return table;
    }

    /// <summary>
    /// Creates a single table cell with the given text, preserving template run properties.
    /// </summary>
    private static TableCell CreateCell(string text, RunProperties? templateRunProps, bool isBold, bool isShaded)
    {
        var cell = new TableCell();

        if (isShaded)
        {
            var cellProps = new TableCellProperties(
                new Shading { Val = ShadingPatternValues.Clear, Fill = "D9E2F3" }
            );
            cell.AppendChild(cellProps);
        }

        var run = new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve });

        // Apply template formatting, then override bold if header
        if (templateRunProps?.CloneNode(true) is RunProperties clonedProps)
        {
            if (isBold)
            {
                clonedProps.Bold = new Bold();
            }
            run.PrependChild(clonedProps);
        }
        else if (isBold)
        {
            run.PrependChild(new RunProperties(new Bold()));
        }

        var paragraph = new Paragraph(run);
        cell.AppendChild(paragraph);

        return cell;
    }

    /// <summary>
    /// Handles the case where a placeholder like [Name] might be split across multiple
    /// runs (e.g. "[" in one run, "Name]" in another) due to Word's internal formatting.
    /// We merge runs within each paragraph, perform the replacement, and keep the
    /// formatting of the first run.
    /// </summary>
    private static void ReplacePlaceholdersInElement(
        OpenXmlElement element,
        Dictionary<string, string> replacements)
    {
        foreach (var paragraph in element.Descendants<Paragraph>().ToList())
        {
            var runs = paragraph.Descendants<Run>().ToList();
            if (runs.Count == 0) continue;

            // Build the full paragraph text and a map of character index → (run index, offset within run)
            var fullText = string.Concat(runs.SelectMany(r => r.Descendants<Text>()).Select(t => t.Text));

            if (!PlaceholderPattern().IsMatch(fullText))
                continue;

            // If the placeholder is split across runs, consolidate all runs into one
            // while preserving the formatting of the first run.
            var firstRun = runs[0];
            var firstRunProps = firstRun.RunProperties?.CloneNode(true);

            // Set the full text on the first run
            var mergedText = fullText;
            foreach (var kvp in replacements)
            {
                mergedText = mergedText.Replace(kvp.Key, kvp.Value, StringComparison.Ordinal);
            }

            // Remove all existing text elements from the first run and set the new text
            foreach (var text in firstRun.Descendants<Text>().ToList())
            {
                text.Remove();
            }

            firstRun.AppendChild(new Text(mergedText) { Space = SpaceProcessingModeValues.Preserve });

            // Restore formatting
            if (firstRun.RunProperties is not null)
            {
                firstRun.RunProperties.Remove();
            }
            if (firstRunProps is not null)
            {
                firstRun.PrependChild(firstRunProps);
            }

            // Remove the other runs
            for (var i = 1; i < runs.Count; i++)
            {
                runs[i].Remove();
            }
        }
    }
}
