using System.ComponentModel;
using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Word layout and document theme operations with specific old-state checks.</summary>
[McpServerToolType]
public static class WordFinalLayoutTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);

    [McpServerTool, Description(
        "Set TwoLinesInOne typography for an exact existing plain-text span, " +
        "with native consent and exact old mode. Affects East Asian typesetting.")]
    public static string WordSetTwoLinesInOne(int documentIndex,string expectedDocumentName,
        int start,string expectedText,int expectedMode,int newMode)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(start<0||string.IsNullOrWhiteSpace(expectedText)||expectedText.Length>200||
                expectedText.IndexOfAny(new[]{'\r','\n','\a','\0'})>=0 ||
                expectedMode is <0 or >6||newMode is <0 or >6)
                return WordContext.Error("invalid_two_lines","Use a 1–200 character span and supported Word enum.");
            object? body=null,range=null;
            try
            {
                body=d.Content;
                if(start+expectedText.Length>=(int)((dynamic)body).End)
                    return WordContext.Error("invalid_range","Range includes Word final paragraph mark.");
                range=d.Range(start,start+expectedText.Length);
                dynamic r=range;
                string Read()=>(int)r.Start==start&&(string)r.Text==expectedText
                    ?((int)r.TwoLinesInOne).ToString(CultureInfo.InvariantCulture)
                    :"[span changed]";
                void Write()=>r.TwoLinesInOne=newMode;
                return WordContext.Apply(ct,(object)d,expectedDocumentName,
                    (string)d.FullName,"Set Word TwoLinesInOne typography",
                    "span "+start+"–"+(start+expectedText.Length),
                    expectedMode.ToString(CultureInfo.InvariantCulture),
                    newMode.ToString(CultureInfo.InvariantCulture),Read,Write);
            }
            finally{OfficeCom.Release(range);OfficeCom.Release(body);}
        });

    [McpServerTool, Description(
        "Group exactly two named floating Word drawing shapes. Requires original " +
        "shape count, both distinct names, matching anchors and local approval.")]
    public static string WordGroupTwoFloatingShapes(int documentIndex,string expectedDocumentName,
        int firstIndex,string firstName,int firstAnchorStart,
        int secondIndex,string secondName,int secondAnchorStart,int expectedShapeCount)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(firstIndex is <1 or >1000||secondIndex is <1 or >1000 ||
                firstIndex==secondIndex || firstIndex>expectedShapeCount ||
                secondIndex>expectedShapeCount || expectedShapeCount is <2 or >1000 ||
                string.IsNullOrWhiteSpace(firstName)||string.IsNullOrWhiteSpace(secondName)||
                firstName==secondName||firstAnchorStart<0||secondAnchorStart<0)
                return WordContext.Error("invalid_group","Use two different floating shapes and exact anchors.");
            object? a=null,b=null,ar=null,br=null,selected=null,group=null;
            try
            {
                a=d.Shapes.Item(firstIndex);b=d.Shapes.Item(secondIndex);
                dynamic first=a,second=b;
                ar=first.Anchor;br=second.Anchor;
                bool Matches()=>(int)d.Shapes.Count==expectedShapeCount &&
                    (string)first.Name==firstName&&(string)second.Name==secondName &&
                    (int)((dynamic)ar).Start==firstAnchorStart &&
                    (int)((dynamic)br).Start==secondAnchorStart;
                if(!Matches())return WordContext.Error("edit_conflict","Shape identity/count changed.");
                string path=(string)d.FullName;
                if(!WordContext.Approve("GROUP two Word floating shapes",
                    firstName+" + "+secondName,
                    expectedShapeCount+" floating shapes",
                    "New group replaces these two shapes; indexes may change"))
                    return WordContext.Error("cancelled","User declined grouping.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Shape group identity changed.");
                try
                {
                    selected=d.Shapes.Range(new string[]{firstName,secondName});
                    group=((dynamic)selected).Group();
                    return Json(new{status=(int)d.Shapes.Count==expectedShapeCount-1
                        ?"applied":"verification_failed",
                        newShapeCount=(int)d.Shapes.Count, saved=false,
                        note="Inspect position/z-order and shape group in Word."});
                }
                catch{return WordContext.Error("partial_failure","Shapes may have been grouped; inspect Word.");}
            }
            finally
            {
                OfficeCom.Release(group);OfficeCom.Release(selected);
                OfficeCom.Release(br);OfficeCom.Release(ar);OfficeCom.Release(b);OfficeCom.Release(a);
            }
        });

    [McpServerTool, Description(
        "Insert a 1–10 row, 1–10 column NESTED Word table inside a specified " +
        "empty existing table cell. Checks exact cell text, parent table and " +
        "native consent; no automatic document save.")]
    public static string WordInsertNestedTable(int documentIndex,string expectedDocumentName,
        int parentTableIndex,int rowIndex,int columnIndex,
        int expectedCellStart,string expectedCellText,
        int nestedRows,int nestedColumns,int expectedTablesCount)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(parentTableIndex is <1 or >1000||parentTableIndex>(int)d.Tables.Count||
                rowIndex is <1 or >1000||columnIndex is <1 or >1000||
                expectedCellStart<0||expectedCellText is null||expectedCellText.Length>1000||
                expectedTablesCount is <1 or >1000||
                nestedRows is <1 or >10||nestedColumns is <1 or >10)
                return WordContext.Error("invalid_nested_table","Inspect parent table and existing empty cell.");
            object? t=null,cell=null,range=null,insertAt=null,created=null;
            try
            {
                t=d.Tables.Item(parentTableIndex);
                dynamic table=t;
                if(rowIndex>(int)table.Rows.Count||columnIndex>(int)table.Columns.Count)
                    return WordContext.Error("cell_outside_table","Parent cell does not exist.");
                cell=table.Cell(rowIndex,columnIndex);
                range=((dynamic)cell).Range;
                dynamic r=range;
                bool Matches()
                {
                    try
                    {
                        string content=(string)r.Text;
                        return (int)d.Tables.Count==expectedTablesCount &&
                            (int)r.Start==expectedCellStart &&
                            content==expectedCellText &&
                            (int)r.Tables.Count==1 &&
                            content=="\r\a"; // Empty Word cell only
                    }
                    catch{return false;}
                }
                if(!Matches())return WordContext.Error("edit_conflict",
                    "Nested-table target must be an empty unmerged cell.");
                string path=(string)d.FullName;
                if(!WordContext.Approve("Insert NESTED Word table",
                    "parent table "+parentTableIndex+" cell ("+rowIndex+","+columnIndex+")",
                    "empty cell",nestedRows+"×"+nestedColumns+" nested table"))
                    return WordContext.Error("cancelled","User declined nested table.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Parent cell or document changed.");
                try
                {
                    insertAt=d.Range(expectedCellStart,expectedCellStart);
                    created=d.Tables.Add(Range:insertAt,NumRows:nestedRows,NumColumns:nestedColumns);
                    return Json(new{status=(int)d.Tables.Count>expectedTablesCount?
                        "invoked_unverified":"verification_failed",saved=false,
                        note="Inspect nested table placement and paragraph/cell geometry in Word."});
                }
                catch{return WordContext.Error("partial_failure","Word may have inserted a nested table. Inspect parent cell.");}
            }
            finally
            {
                OfficeCom.Release(created);OfficeCom.Release(insertAt);
                OfficeCom.Release(range);OfficeCom.Release(cell);OfficeCom.Release(t);
            }
        });

    private static string? ApprovedTheme(string? input)
    {
        if(string.IsNullOrWhiteSpace(input)||!Path.IsPathFullyQualified(input)||
            input.StartsWith(@"\\",StringComparison.Ordinal)||
            !string.Equals(Path.GetExtension(input),".thmx",StringComparison.OrdinalIgnoreCase))
            return null;
        try
        {
            string full=Path.GetFullPath(input);
            var f=new FileInfo(full);
            if(!f.Exists||f.Length is <=0 or >10_000_000 ||
                (f.Attributes & FileAttributes.ReparsePoint)!=0)
                return null;
            string dir=Path.GetDirectoryName(full)!;
            if((new DirectoryInfo(dir).Attributes & FileAttributes.ReparsePoint)!=0)
                return null;
            string? allow=Environment.GetEnvironmentVariable("MSMCP_ALLOWED_THEMES");
            return allow?.Split('|',StringSplitOptions.RemoveEmptyEntries).Any(p=>
                Path.IsPathFullyQualified(p.Trim()) &&
                string.Equals(Path.GetFullPath(p.Trim()),full,
                    StringComparison.OrdinalIgnoreCase))==true ?full:null;
        }
        catch{return null;}
    }

    [McpServerTool, Description(
        "Apply a specific allowlisted local .thmx theme (including its font and " +
        "color scheme), requiring original ActiveTheme and file SHA-256. Never " +
        "loads network/theme paths. Local consent; no auto-save.")]
    public static string WordApplyLocalDocumentTheme(int documentIndex,string expectedDocumentName,
        string expectedActiveTheme,string themeFilePath)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            string? approved=ApprovedTheme(themeFilePath);
            if(approved is null||expectedActiveTheme is null||expectedActiveTheme.Length>150)
                return WordContext.Error("invalid_theme","Use exact MSMCP_ALLOWED_THEMES .thmx whitelist.");
            string hash=Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(approved)));
            bool Matches()=>Convert.ToString(d.ActiveTheme)==expectedActiveTheme &&
                ApprovedTheme(approved)==approved &&
                Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(approved)))==hash;
            if(!Matches())return WordContext.Error("edit_conflict","Theme/current document changed.");
            string path=(string)d.FullName;
            if(!WordContext.Approve("Apply Word document theme file",
                expectedDocumentName,expectedActiveTheme,approved+" (may reformat document fonts and colors)"))
                return WordContext.Error("cancelled","User declined document theme.");
            ct.ThrowIfCancellationRequested();
            if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                return WordContext.Error("scope_changed","Theme file bytes or document changed.");
            try
            {
                d.ApplyDocumentTheme(approved);
                return Json(new{status="invoked_unverified",
                    activeTheme=Convert.ToString(d.ActiveTheme),saved=false,
                    note="Review every affected font, color and formatting in Word."});
            }
            catch{return WordContext.Error("partial_failure","Word rejected theme or partially applied it. Inspect document.");}
        });

    [McpServerTool, Description(
        "Apply an installed Quick Style set by exact short Word style-set name, " +
        "requiring original Normal style font and style count plus native consent. " +
        "May reformat document-wide styles.")]
    public static string WordApplyQuickStyleSet(int documentIndex,string expectedDocumentName,
        string styleSetName,int expectedStyleCount,string expectedNormalFontName)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(string.IsNullOrWhiteSpace(styleSetName)||styleSetName.Length>70||
                !styleSetName.All(c=>char.IsLetterOrDigit(c)||c is ' ' or '-' or '_')||
                expectedStyleCount is <1 or >5000||
                string.IsNullOrWhiteSpace(expectedNormalFontName))
                return WordContext.Error("invalid_style_set","Use a known installed Word style set.");
            object? normal=null,font=null;
            try
            {
                normal=d.Styles.Item(-1);font=((dynamic)normal).Font;
                bool Matches()=>(int)d.Styles.Count==expectedStyleCount &&
                    (string)((dynamic)font).Name==expectedNormalFontName;
                if(!Matches())return WordContext.Error("edit_conflict","Normal style or total style count changed.");
                string path=(string)d.FullName;
                if(!WordContext.Approve("Apply Word Quick Style set",
                    expectedDocumentName,expectedStyleCount+" styles; Normal font "+expectedNormalFontName,
                    "Apply style set "+styleSetName+"; may reformat whole document"))
                    return WordContext.Error("cancelled","User declined style set.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Document changed during approval.");
                try
                {
                    d.ApplyQuickStyleSet2(Style:styleSetName);
                    return Json(new{status="invoked_unverified",saved=false,
                        note="Check headings, fonts and style gallery in Word."});
                }
                catch{return WordContext.Error("partial_failure","Quick Style set may not be installed; inspect document.");}
            }
            finally{OfficeCom.Release(font);OfficeCom.Release(normal);}
        });
}
