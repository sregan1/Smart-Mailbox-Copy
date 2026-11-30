using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace SmartMailboxCopy;

/// <summary>A cell: a string or a number, with one of the <see cref="XlsxStyle"/> looks.</summary>
internal readonly record struct XCell(object? Value, int Style = 0);

/// <summary>The few looks the report needs. The numbers are the cell formats in styles.xml below.</summary>
internal static class XlsxStyle
{
    public const int Normal = 0, Header = 1, Title = 2, Good = 3, Warn = 4, Bad = 5, Wrap = 6, Label = 7, Number = 8;
}

internal sealed class XlsxSheet
{
    public XlsxSheet(string name) => Name = name;
    public string Name { get; }
    public List<XCell[]> Rows { get; } = new();
    public double[] ColumnWidths { get; set; } = Array.Empty<double>();
    /// <summary>First row is a header: it is frozen and gets a filter. Off for the free-form summary sheet.</summary>
    public bool TableLayout { get; set; } = true;
    public void Add(params XCell[] cells) => Rows.Add(cells);
}

/// <summary>
/// Writes a plain .xlsx workbook (a zip of XML parts) with no library: text is stored inline, numbers as numbers, with a few fixed cell styles.
/// Enough for a report that opens cleanly in Excel, LibreOffice and Google Sheets.
/// </summary>
internal static class XlsxWriter
{
    public static void Save(string path, IReadOnlyList<XlsxSheet> sheets)
    {
        using var fs = new FileStream(path, FileMode.Create, FileAccess.Write);
        using var zip = new ZipArchive(fs, ZipArchiveMode.Create);

        void Part(string name, string xml)
        {
            var e = zip.CreateEntry(name, CompressionLevel.Optimal);
            using var w = new StreamWriter(e.Open(), new UTF8Encoding(false));
            w.Write(xml);
        }

        const string Decl = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
        var ct = new StringBuilder(Decl + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
        var wb = new StringBuilder(Decl + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets>");
        var rels = new StringBuilder(Decl + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
        for (var i = 0; i < sheets.Count; i++)
        {
            var n = i + 1;
            ct.Append($"<Override PartName=\"/xl/worksheets/sheet{n}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
            wb.Append($"<sheet name=\"{Esc(SheetName(sheets[i].Name))}\" sheetId=\"{n}\" r:id=\"rId{n}\"/>");
            rels.Append($"<Relationship Id=\"rId{n}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet{n}.xml\"/>");
            Part($"xl/worksheets/sheet{n}.xml", SheetXml(sheets[i]));
        }
        rels.Append($"<Relationship Id=\"rId{sheets.Count + 1}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/></Relationships>");
        Part("[Content_Types].xml", ct.Append("</Types>").ToString());
        Part("_rels/.rels", Decl + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>");
        Part("xl/workbook.xml", wb.Append("</sheets></workbook>").ToString());
        Part("xl/_rels/workbook.xml.rels", rels.ToString());
        Part("xl/styles.xml", Decl + Styles);
    }

    // fonts: 0 normal, 1 bold, 2 bold white, 3 bold 16.  fills: 0 none, 1 gray125 (required), 2 header blue, 3 green, 4 amber, 5 red.
    // cellXfs match XlsxStyle: 0 normal, 1 header, 2 title, 3 good, 4 warn, 5 bad, 6 wrap, 7 label, 8 number (#,##0).
    private const string Styles =
        "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
        "<fonts count=\"4\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"11\"/><name val=\"Calibri\"/></font>" +
        "<font><b/><sz val=\"11\"/><color rgb=\"FFFFFFFF\"/><name val=\"Calibri\"/></font><font><b/><sz val=\"16\"/><name val=\"Calibri\"/></font></fonts>" +
        "<fills count=\"6\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill>" +
        "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF1F4E79\"/></patternFill></fill>" +
        "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFC6EFCE\"/></patternFill></fill>" +
        "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFFFEB9C\"/></patternFill></fill>" +
        "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFFFC7CE\"/></patternFill></fill></fills>" +
        "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
        "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
        "<cellXfs count=\"9\">" +
        "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" +
        "<xf numFmtId=\"0\" fontId=\"2\" fillId=\"2\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\" applyAlignment=\"1\"><alignment vertical=\"center\" wrapText=\"1\"/></xf>" +
        "<xf numFmtId=\"0\" fontId=\"3\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>" +
        "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"3\" borderId=\"0\" xfId=\"0\" applyFill=\"1\"/>" +
        "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"4\" borderId=\"0\" xfId=\"0\" applyFill=\"1\"/>" +
        "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"5\" borderId=\"0\" xfId=\"0\" applyFill=\"1\"/>" +
        "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyAlignment=\"1\"><alignment vertical=\"top\" wrapText=\"1\"/></xf>" +
        "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>" +
        "<xf numFmtId=\"3\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>" +
        "</cellXfs><cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>";

    private static string SheetXml(XlsxSheet s)
    {
        var sb = new StringBuilder("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
        sb.Append(s.TableLayout && s.Rows.Count > 1
            ? "<sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/></sheetView></sheetViews>"
            : "<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>");
        if (s.ColumnWidths.Length > 0)
        {
            sb.Append("<cols>");
            for (var c = 0; c < s.ColumnWidths.Length; c++)
                sb.Append($"<col min=\"{c + 1}\" max=\"{c + 1}\" width=\"{s.ColumnWidths[c].ToString(CultureInfo.InvariantCulture)}\" customWidth=\"1\"/>");
            sb.Append("</cols>");
        }
        sb.Append("<sheetData>");
        var widest = 1;
        for (var r = 0; r < s.Rows.Count; r++)
        {
            var row = s.Rows[r]; widest = Math.Max(widest, row.Length);
            sb.Append($"<row r=\"{r + 1}\">");
            for (var c = 0; c < row.Length; c++)
            {
                var cell = row[c]; var addr = Col(c) + (r + 1);
                switch (cell.Value)
                {
                    case null: if (cell.Style != 0) sb.Append($"<c r=\"{addr}\" s=\"{cell.Style}\"/>"); break;
                    case string t when t.Length == 0: if (cell.Style != 0) sb.Append($"<c r=\"{addr}\" s=\"{cell.Style}\"/>"); break;
                    case string t: sb.Append($"<c r=\"{addr}\" t=\"inlineStr\" s=\"{cell.Style}\"><is><t xml:space=\"preserve\">{Esc(t)}</t></is></c>"); break;
                    case int or long or short or byte: sb.Append($"<c r=\"{addr}\" s=\"{(cell.Style == 0 ? XlsxStyle.Number : cell.Style)}\"><v>{Convert.ToInt64(cell.Value, CultureInfo.InvariantCulture)}</v></c>"); break;
                    case double d: sb.Append($"<c r=\"{addr}\" s=\"{cell.Style}\"><v>{d.ToString("R", CultureInfo.InvariantCulture)}</v></c>"); break;
                    default: sb.Append($"<c r=\"{addr}\" t=\"inlineStr\" s=\"{cell.Style}\"><is><t xml:space=\"preserve\">{Esc(cell.Value.ToString() ?? "")}</t></is></c>"); break;
                }
            }
            sb.Append("</row>");
        }
        sb.Append("</sheetData>");
        if (s.TableLayout && s.Rows.Count > 1) sb.Append($"<autoFilter ref=\"A1:{Col(widest - 1)}{s.Rows.Count}\"/>");
        return sb.Append("</worksheet>").ToString();
    }

    /// <summary>0 becomes A, 25 Z, 26 AA.</summary>
    private static string Col(int index)
    {
        var s = "";
        for (var i = index + 1; i > 0; i = (i - 1) / 26) s = (char)('A' + (i - 1) % 26) + s;
        return s;
    }

    /// <summary>Sheet names: at most 31 characters, none of : \ / ? * [ ]</summary>
    private static string SheetName(string name)
    {
        var clean = new string(name.Select(ch => ":\\/?*[]".Contains(ch) ? '-' : ch).ToArray());
        return clean.Length > 31 ? clean[..31] : clean;
    }

    /// <summary>XML-escapes text, drops characters XML cannot hold, and stays under Excel's 32,767-character cell limit.</summary>
    private static string Esc(string text)
    {
        if (text.Length > 32000) text = text[..32000] + "…";
        var sb = new StringBuilder(text.Length + 16);
        foreach (var ch in text)
        {
            if (ch < 0x20 && ch is not ('\t' or '\n' or '\r')) continue;
            switch (ch)
            {
                case '&': sb.Append("&amp;"); break;
                case '<': sb.Append("&lt;"); break;
                case '>': sb.Append("&gt;"); break;
                case '"': sb.Append("&quot;"); break;
                default: sb.Append(ch); break;
            }
        }
        return sb.ToString();
    }
}
