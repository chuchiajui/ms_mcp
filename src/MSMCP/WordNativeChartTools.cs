using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Word-native chart shapes; these may activate an Office embedded workbook.
/// No chart data-workbook writes or implicit document saving are performed.
/// </summary>
[McpServerToolType]
public static class WordNativeChartTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);
    private static bool ChartTypeAllowed(int type) => type is 51 or 57 or 4 or 5 or 1 or -4169;
    private static string Str(int n) => n.ToString(CultureInfo.InvariantCulture);

    [McpServerTool, Description(
        "List a bounded page of native inline/floating Word charts. OLE legacy " +
        "charts are not included; read-only. Chart content may be private.")]
    public static string WordListNativeCharts(int documentIndex,
        string expectedDocumentName, int startIndex = 1, int pageSize = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (startIndex is < 1 or > 5000 || pageSize is < 1 or > 30)
                return WordContext.Error("invalid_page", "Use startIndex >=1 and pageSize 1–30.");
            var items = new List<object>();
            int inlineCount = (int)d.InlineShapes.Count, floatingCount = (int)d.Shapes.Count;
            for (int i = startIndex; i <= Math.Min(inlineCount, startIndex + pageSize - 1); i++)
            {
                object? shape = null, range = null;
                try
                {
                    shape = d.InlineShapes.Item(i);
                    dynamic sh = shape;
                    if (!(bool)sh.HasChart) continue;
                    range = sh.Range;
                    items.Add(new { kind = "inline", index = i,
                        anchorStart = (int)((dynamic)range).Start });
                }
                catch { /* This shape may not be a modern chart. */ }
                finally { OfficeCom.Release(range); OfficeCom.Release(shape); }
            }
            for (int i = startIndex; i <= Math.Min(floatingCount, startIndex + pageSize - 1); i++)
            {
                object? shape = null, range = null;
                try
                {
                    shape = d.Shapes.Item(i);
                    dynamic sh = shape;
                    if (!(bool)sh.HasChart) continue;
                    range = sh.Anchor;
                    items.Add(new { kind = "floating", index = i,
                        name = WordContext.Short((string)sh.Name, 120),
                        anchorStart = (int)((dynamic)range).Start });
                }
                catch { /* Ignore non-chart or legacy OLE shapes. */ }
                finally { OfficeCom.Release(range); OfficeCom.Release(shape); }
            }
            return Json(new { inlineShapeCount = inlineCount,
                floatingShapeCount = floatingCount, items,
                note = "Index positions are not stable IDs; inspect again immediately before mutation." });
        });

    [McpServerTool, Description(
        "Inspect an embedded native inline chart's anchor, type, style, title " +
        "and legend status. Returns no data workbook values. Read-only.")]
    public static string WordInspectNativeInlineChart(int documentIndex,
        string expectedDocumentName, int shapeIndex) =>
        InspectChart(documentIndex, expectedDocumentName, shapeIndex, false);

    [McpServerTool, Description(
        "Inspect an existing floating Word-native chart by shape index. " +
        "Returns chart type/style/title/legend status and anchor; read-only.")]
    public static string WordInspectNativeFloatingChart(int documentIndex,
        string expectedDocumentName, int shapeIndex) =>
        InspectChart(documentIndex, expectedDocumentName, shapeIndex, true);

    private static string InspectChart(int documentIndex, string name, int index, bool floating) =>
        WordContext.Read(documentIndex, name, d =>
        {
            if (index is < 1 or > 5000 ||
                index > (floating ? (int)d.Shapes.Count : (int)d.InlineShapes.Count))
                return WordContext.Error("invalid_chart", "Select an existing native chart shape.");
            object? shape = null, chart = null, anchor = null, title = null;
            try
            {
                shape = floating ? (object)d.Shapes.Item(index) :
                    (object)d.InlineShapes.Item(index);
                dynamic sh = shape;
                if (!(bool)sh.HasChart)
                    return WordContext.Error("not_chart", "This shape is not a native Word chart.");
                chart = sh.Chart;
                dynamic c = chart;
                anchor = floating ? (object)sh.Anchor : (object)sh.Range;
                bool hasTitle = (bool)c.HasTitle;
                string? titleText = null;
                if (hasTitle)
                {
                    title = c.ChartTitle;
                    titleText = WordContext.Short((string)((dynamic)title).Text, 300);
                }
                return Json(new {
                    kind = floating ? "floating" : "inline", shapeIndex = index,
                    shapeName = floating ? Convert.ToString(sh.Name) : null,
                    anchorStart = (int)((dynamic)anchor).Start,
                    chartType = (int)c.ChartType, chartStyle = (int)c.ChartStyle,
                    hasTitle, titleText, hasLegend = (bool)c.HasLegend,
                    plotBy = (int)c.PlotBy,
                    note = "Embedded chart workbook values are NOT included in this inspection."
                });
            }
            finally
            {
                OfficeCom.Release(title); OfficeCom.Release(anchor);
                OfficeCom.Release(chart); OfficeCom.Release(shape);
            }
        });

    [McpServerTool, Description(
        "Insert an INLINE native Word chart at an exact collapsed body offset. " +
        "May start Office's chart workbook editor. Requires old inline-shape " +
        "count, exact surrounding text, native approval and post-consent checks.")]
    public static string WordInsertNativeInlineChart(int documentIndex,
        string expectedDocumentName, int position, string expectedLeftText,
        string expectedRightText, int expectedInlineShapeCount, int chartType) =>
        InsertChart(documentIndex, expectedDocumentName, position,
            expectedLeftText, expectedRightText, expectedInlineShapeCount,
            chartType, false, 0, 0, 0, 0);

    [McpServerTool, Description(
        "Insert a FLOATING Word-native chart anchored at exact body offset. " +
        "Requires exact old floating-shape count, chart type, point dimensions, " +
        "native approval; the chart workbook editor may open.")]
    public static string WordInsertNativeFloatingChart(int documentIndex,
        string expectedDocumentName, int position, string expectedLeftText,
        string expectedRightText, int expectedFloatingShapeCount, int chartType,
        double leftPt, double topPt, double widthPt, double heightPt) =>
        InsertChart(documentIndex, expectedDocumentName, position,
            expectedLeftText, expectedRightText, expectedFloatingShapeCount,
            chartType, true, leftPt, topPt, widthPt, heightPt);

    private static string InsertChart(int documentIndex, string name, int position,
        string leftText, string rightText, int expectedCount, int chartType,
        bool floating, double left, double top, double width, double height) =>
        WordContext.Write(documentIndex, name, (ct,d) =>
        {
            if (position < 0 || leftText is null || rightText is null ||
                leftText.Length > 80 || rightText.Length > 80 ||
                leftText.IndexOfAny(new[] {'\r','\n','\a'}) >= 0 ||
                rightText.IndexOfAny(new[] {'\r','\n','\a'}) >= 0 ||
                !ChartTypeAllowed(chartType) ||
                expectedCount is < 0 or > 1000 ||
                (floating && (!new[] {left,top,width,height}.All(double.IsFinite) ||
                    left is < 0 or > 1000 || top is < 0 or > 1000 ||
                    width is < 80 or > 800 || height is < 80 or > 800)))
                return WordContext.Error("invalid_chart_insert", "Use approved native chart type and bounded anchor/dimensions.");
            object? body = null, insertion = null, created = null;
            try
            {
                body = d.Content;
                int end = (int)((dynamic)body).End;
                if (position < leftText.Length || position + rightText.Length >= end)
                    return WordContext.Error("invalid_anchor", "Chart insertion anchor is outside body.");
                insertion = d.Range(position,position);
                dynamic range = insertion;
                bool Matches()
                {
                    object? l=null,r=null;
                    try
                    {
                        l = d.Range(position-leftText.Length,position);
                        r = d.Range(position,position+rightText.Length);
                        int count = floating ? (int)d.Shapes.Count : (int)d.InlineShapes.Count;
                        return count == expectedCount &&
                            (int)range.Start == position && (int)range.End == position &&
                            (int)range.Tables.Count == 0 &&
                            (string)((dynamic)l).Text == leftText &&
                            (string)((dynamic)r).Text == rightText;
                    }
                    catch {return false;}
                    finally {OfficeCom.Release(l);OfficeCom.Release(r);}
                }
                if(!Matches())return WordContext.Error("edit_conflict","Chart anchor or shape count changed.");
                string path=(string)d.FullName;
                if(!WordContext.Approve("Insert native Word chart",
                    "offset "+position+(floating?" floating":" inline"),
                    expectedCount+" shapes in target collection",
                    "Chart type "+chartType+"; may activate embedded Office chart workbook; no automatic DOCX save"))
                    return WordContext.Error("cancelled","User declined chart insertion.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,name,path)||!Matches())
                    return WordContext.Error("scope_changed","Document or chart anchor changed during consent.");
                try
                {
                    if(floating)
                        created=d.Shapes.AddChart2(Style:-1,Type:chartType,
                            Left:(float)left,Top:(float)top,Width:(float)width,
                            Height:(float)height,Anchor:insertion);
                    else
                        created=d.InlineShapes.AddChart(Type:chartType,Range:insertion);
                    int observed=floating?(int)d.Shapes.Count:(int)d.InlineShapes.Count;
                    return Json(new{status=observed==expectedCount+1?"created_unverified":"verification_failed",
                        chartType,kind=floating?"floating":"inline",
                        saved=false,automaticRollback=false,
                        note="Chart may open an embedded workbook. Verify anchor, data, appearance and document state in Word."});
                }
                catch {return WordContext.Error("partial_failure",
                    "A chart or workbook may have been created before failure; inspect Word before retrying.");}
            }
            finally {OfficeCom.Release(created);OfficeCom.Release(insertion);OfficeCom.Release(body);}
        });

    [McpServerTool, Description("Change an existing inline Word-native chart's type (supported 2-D types only), matching exact old type and anchor.")]
    public static string WordSetNativeChartType(int documentIndex,string expectedDocumentName,
        int shapeIndex,int expectedAnchorStart,int expectedType,int newType) =>
        ChangeChart(documentIndex,expectedDocumentName,shapeIndex,expectedAnchorStart,
            "type",Str(expectedType),Str(newType));

    [McpServerTool, Description("Set one native inline chart style to an integer 1–48, checking old style and anchor before approval.")]
    public static string WordSetNativeChartStyle(int documentIndex,string expectedDocumentName,
        int shapeIndex,int expectedAnchorStart,int expectedStyle,int newStyle) =>
        ChangeChart(documentIndex,expectedDocumentName,shapeIndex,expectedAnchorStart,
            "style",Str(expectedStyle),Str(newStyle));

    [McpServerTool, Description("Show/hide native Word inline chart title, requiring exact previous visibility and anchor.")]
    public static string WordSetNativeChartTitleVisibility(int documentIndex,string expectedDocumentName,
        int shapeIndex,int expectedAnchorStart,bool expectedVisible,bool newVisible) =>
        ChangeChart(documentIndex,expectedDocumentName,shapeIndex,expectedAnchorStart,
            "titleVisible",expectedVisible?"true":"false",newVisible?"true":"false");

    [McpServerTool, Description("Set text of an existing visible Word-native inline chart title with old title and anchor checks.")]
    public static string WordSetNativeChartTitleText(int documentIndex,string expectedDocumentName,
        int shapeIndex,int expectedAnchorStart,string expectedTitle,string newTitle) =>
        ChangeChart(documentIndex,expectedDocumentName,shapeIndex,expectedAnchorStart,
            "title",expectedTitle,newTitle);

    [McpServerTool, Description("Show or hide native Word inline chart legend with expected previous visibility and anchor.")]
    public static string WordSetNativeChartLegendVisibility(int documentIndex,string expectedDocumentName,
        int shapeIndex,int expectedAnchorStart,bool expectedVisible,bool newVisible) =>
        ChangeChart(documentIndex,expectedDocumentName,shapeIndex,expectedAnchorStart,
            "legendVisible",expectedVisible?"true":"false",newVisible?"true":"false");

    [McpServerTool, Description("Change visible Word chart legend position (Excel XlLegendPosition enum) after checking previous position.")]
    public static string WordSetNativeChartLegendPosition(int documentIndex,string expectedDocumentName,
        int shapeIndex,int expectedAnchorStart,int expectedPosition,int newPosition) =>
        ChangeChart(documentIndex,expectedDocumentName,shapeIndex,expectedAnchorStart,
            "legendPosition",Str(expectedPosition),Str(newPosition));

    [McpServerTool, Description("Switch native Word inline chart data series between by-rows (1) and by-columns (2), no workbook edits.")]
    public static string WordSetNativeChartPlotBy(int documentIndex,string expectedDocumentName,
        int shapeIndex,int expectedAnchorStart,int expectedPlotBy,int newPlotBy) =>
        ChangeChart(documentIndex,expectedDocumentName,shapeIndex,expectedAnchorStart,
            "plotBy",Str(expectedPlotBy),Str(newPlotBy));

    private static bool ValidSetting(string kind,string value)
    {
        if(kind=="title")return value is not null && value.Length <= 160 &&
            value.IndexOfAny(new[]{'\r','\n','\a','\0'})<0;
        if(kind is "titleVisible" or "legendVisible")return value is "true" or "false";
        if(!int.TryParse(value,NumberStyles.Integer,CultureInfo.InvariantCulture,out int n))return false;
        return kind switch
        {
            "type"=>ChartTypeAllowed(n),
            "style"=>n is >=1 and <=48,
            "plotBy"=>n is 1 or 2,
            "legendPosition"=>n is -4160 or -4107 or -4152 or -4159 or 5,
            _=>false
        };
    }

    private static string ChangeChart(int documentIndex,string name,int shapeIndex,
        int expectedAnchorStart,string property,string expected,string next) =>
        WordContext.Write(documentIndex,name,(ct,d)=>
        {
            if(shapeIndex is <1 or >5000 || shapeIndex>(int)d.InlineShapes.Count ||
                expectedAnchorStart<0 || !ValidSetting(property,expected) ||
                !ValidSetting(property,next))
                return WordContext.Error("invalid_chart_setting","Inspect current native inline chart and supply supported old/new values.");
            object? shape=null,range=null,chart=null,extra=null;
            try
            {
                shape=d.InlineShapes.Item(shapeIndex);
                dynamic sh=shape;
                if(!(bool)sh.HasChart)
                    return WordContext.Error("not_chart","Shape is not a native chart.");
                range=sh.Range; chart=sh.Chart;
                dynamic anchor=range,c=chart;
                if(property=="title"&&!(bool)c.HasTitle)
                    return WordContext.Error("chart_title_missing","Enable chart title first.");
                if(property=="legendPosition"&&!(bool)c.HasLegend)
                    return WordContext.Error("chart_legend_missing","Enable chart legend first.");
                if(property=="title")extra=c.ChartTitle;
                if(property=="legendPosition")extra=c.Legend;
                dynamic e=extra!;
                string Read()
                {
                    if(!(bool)sh.HasChart||(int)anchor.Start!=expectedAnchorStart)
                        return "[chart identity changed]";
                    return property switch
                    {
                        "type"=>Str((int)c.ChartType),
                        "style"=>Str((int)c.ChartStyle),
                        "titleVisible"=>(bool)c.HasTitle?"true":"false",
                        "title"=>(bool)c.HasTitle?(string)e.Text:"[title missing]",
                        "legendVisible"=>(bool)c.HasLegend?"true":"false",
                        "legendPosition"=>(bool)c.HasLegend?Str((int)e.Position):"[legend missing]",
                        "plotBy"=>Str((int)c.PlotBy),
                        _=>"[unknown property]"
                    };
                }
                void Write()
                {
                    switch(property)
                    {
                        case "type":c.ChartType=int.Parse(next,CultureInfo.InvariantCulture);break;
                        case "style":c.ChartStyle=int.Parse(next,CultureInfo.InvariantCulture);break;
                        case "titleVisible":c.HasTitle=next=="true";break;
                        case "title":e.Text=next;break;
                        case "legendVisible":c.HasLegend=next=="true";break;
                        case "legendPosition":e.Position=int.Parse(next,CultureInfo.InvariantCulture);break;
                        case "plotBy":c.PlotBy=int.Parse(next,CultureInfo.InvariantCulture);break;
                    }
                }
                return WordContext.Apply(ct,(object)d,name,(string)d.FullName,
                    "Edit native Word chart "+property,
                    "inline chart shape "+shapeIndex+" anchor "+expectedAnchorStart,
                    expected,next,Read,Write);
            }
            finally{OfficeCom.Release(extra);OfficeCom.Release(chart);OfficeCom.Release(range);OfficeCom.Release(shape);}
        });
}
