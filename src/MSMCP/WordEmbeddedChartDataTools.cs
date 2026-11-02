using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Embedded chart workbook operations only. External linked charts never
/// permitted. ChartData.Activate opens Office's embedded data editor.
/// </summary>
[McpServerToolType]
public static class WordEmbeddedChartDataTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);
    private static string F(double x) => x.ToString("R",CultureInfo.InvariantCulture);

    [McpServerTool, Description(
        "Inspect one cell of an EMBEDDED (not linked) Word chart data workbook, " +
        "after explicit local consent to activate Office chart editor. Only " +
        "sheet 1, rows 1–100, columns 1–20; no file save.")]
    public static string WordInspectEmbeddedChartCell(int documentIndex,
        string expectedDocumentName,int shapeIndex,int expectedShapeStart,
        int row,int column) =>
        InspectOrChange(documentIndex,expectedDocumentName,shapeIndex,
            expectedShapeStart,row,column,false,0,0);

    [McpServerTool, Description(
        "Change a NUMERIC cell in the EMBEDDED Word chart workbook (not a linked " +
        "Excel file). Requires separate MSMCP_ENABLE_CHART_DATA=1, exact old " +
        "number, active chart identity and native approval. Never saves Excel.")]
    public static string WordSetEmbeddedChartCellNumber(int documentIndex,
        string expectedDocumentName,int shapeIndex,int expectedShapeStart,
        int row,int column,double expectedNumber,double newNumber) =>
        InspectOrChange(documentIndex,expectedDocumentName,shapeIndex,
            expectedShapeStart,row,column,true,expectedNumber,newNumber);

    private static string InspectOrChange(int index,string name,int shapeIndex,
        int anchorStart,int row,int column,bool change,double oldValue,double nextValue) =>
        WordContext.Write(index,name,(ct,d) =>
        {
            if(Environment.GetEnvironmentVariable("MSMCP_ENABLE_CHART_DATA")!="1" ||
                shapeIndex is <1 or >5000 || shapeIndex>(int)d.InlineShapes.Count ||
                anchorStart<0 || row is <1 or >100||column is <1 or >20 ||
                !double.IsFinite(oldValue)||!double.IsFinite(nextValue))
                return WordContext.Error("chart_data_disabled",
                    "Explicit chart data opt-in and bounded numeric sheet-1 cell required.");
            object? shape=null,range=null,chart=null,data=null,book=null,sheet=null,cell=null;
            try
            {
                shape=d.InlineShapes.Item(shapeIndex);
                dynamic sh=shape;
                if(!(bool)sh.HasChart)
                    return WordContext.Error("not_chart","Inline shape is not a chart.");
                range=sh.Range;
                chart=sh.Chart;
                data=((dynamic)chart).ChartData;
                dynamic chartData=data;
                if((bool)chartData.IsLinked)
                    return WordContext.Error("linked_data_forbidden","External Excel links cannot be accessed or edited.");
                int start=(int)((dynamic)range).Start;
                if(start!=anchorStart)
                    return WordContext.Error("edit_conflict","Chart anchor changed.");
                string path=(string)d.FullName;
                if(!WordContext.Approve(change?"EDIT embedded chart cell":"OPEN embedded chart data",
                    "chart "+shapeIndex+" cell R"+row+"C"+column,
                    "Embedded workbook only; no external linked data",
                    change?"Change numeric value with exact old-state check":
                           "Inspect one cell; opens Office chart data editor"))
                    return WordContext.Error("cancelled","User declined embedded chart access.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,name,path) ||
                    (int)((dynamic)range).Start!=anchorStart ||
                    (bool)chartData.IsLinked ||
                    Environment.GetEnvironmentVariable("MSMCP_ENABLE_CHART_DATA")!="1")
                    return WordContext.Error("scope_changed","Chart or permission changed during approval.");
                try
                {
                    chartData.Activate(); // Microsoft requires before Workbook.
                    book=chartData.Workbook;
                    sheet=((dynamic)book).Worksheets.Item(1);
                    cell=((dynamic)sheet).Cells.Item(row,column);
                    dynamic c=cell;
                    if((bool)c.HasFormula)
                        return WordContext.Error("formula_cell","Refuse to modify or inspect formula-backed cells.");
                    object? raw=c.Value2;
                    if(!change)
                    {
                        string value=WordContext.Short(Convert.ToString(raw,CultureInfo.InvariantCulture),200);
                        return Json(new {status="inspected",row,column,value,
                            valueType=raw?.GetType().Name,
                            saved=false,note="Chart editor was activated. Chart/workbook is embedded, not linked."});
                    }
                    if(raw is null ||
                        !double.TryParse(Convert.ToString(raw,CultureInfo.InvariantCulture),
                            NumberStyles.Float,CultureInfo.InvariantCulture,out double current) ||
                        current!=oldValue)
                        return WordContext.Error("edit_conflict","Embedded cell is not the expected number.");
                    c.Value2=nextValue;
                    object? after=c.Value2;
                    bool verified=double.TryParse(Convert.ToString(after,CultureInfo.InvariantCulture),
                        NumberStyles.Float,CultureInfo.InvariantCulture,out double valueAfter) &&
                        valueAfter==nextValue;
                    return Json(new{status=verified?"applied":"verification_failed",
                        row,column,oldValue=F(oldValue),newValue=F(nextValue),
                        saved=false,automaticRollback=false,
                        note="Inspect chart series and Word document. Embedded workbook may remain open."});
                }
                catch
                {
                    return WordContext.Error("partial_failure",
                        "Chart data editor may have activated or cell may have changed. Inspect Office.");
                }
            }
            finally
            {
                OfficeCom.Release(cell);OfficeCom.Release(sheet);OfficeCom.Release(book);
                OfficeCom.Release(data);OfficeCom.Release(chart);OfficeCom.Release(range);OfficeCom.Release(shape);
            }
        });
}
