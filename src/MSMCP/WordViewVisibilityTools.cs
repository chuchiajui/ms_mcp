using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Per-window native Word view controls; no document content changes.</summary>
[McpServerToolType]
public static class WordViewVisibilityTools
{
    [McpServerTool, Description(
        "Inspect active Word document window display of bookmarks, hidden text, " +
        "drawings and picture placeholders. Read-only.")]
    public static string WordInspectViewVisibility(int documentIndex,string expectedDocumentName)=>
        WordContext.Read(documentIndex,expectedDocumentName,d=>
        {
            object? window=null,view=null;
            try
            {
                window=d.ActiveWindow;
                view=((dynamic)window).View;
                dynamic v=view;
                return JsonSerializer.Serialize(new{
                    showBookmarks=(bool)v.ShowBookmarks,
                    showHiddenText=(bool)v.ShowHiddenText,
                    showDrawings=(bool)v.ShowDrawings,
                    showPicturePlaceholders=(bool)v.ShowPicturePlaceHolders,
                    note="Window display options may differ from the exported/printed document."});
            }
            finally{OfficeCom.Release(view);OfficeCom.Release(window);}
        });

    [McpServerTool, Description(
        "Toggle square-bracket bookmark indicators in Word's active window. " +
        "Requires exact previous visibility and native consent; does not save.")]
    public static string WordSetViewShowBookmarks(int documentIndex,string expectedDocumentName,
        bool expectedVisible,bool newVisible)=>
        Change(documentIndex,expectedDocumentName,"bookmarks",expectedVisible,newVisible);

    [McpServerTool, Description(
        "Toggle display of text formatted Hidden in Word's active window. " +
        "Requires old visibility and native consent; does not alter hidden-text formatting.")]
    public static string WordSetViewShowHiddenText(int documentIndex,string expectedDocumentName,
        bool expectedVisible,bool newVisible)=>
        Change(documentIndex,expectedDocumentName,"hiddenText",expectedVisible,newVisible);

    private static string Change(int index,string name,string property,bool expected,bool next)=>
        WordContext.Write(index,name,(ct,d)=>
        {
            object? window=null,view=null;
            try
            {
                window=d.ActiveWindow;
                view=((dynamic)window).View;
                dynamic v=view;
                string Read()=>(property=="bookmarks"?(bool)v.ShowBookmarks:(bool)v.ShowHiddenText)?"true":"false";
                void Write()
                {
                    if(property=="bookmarks")v.ShowBookmarks=next;
                    else v.ShowHiddenText=next;
                }
                return WordContext.Apply(ct,(object)d,name,(string)d.FullName,
                    "Word active window display: "+property,name,
                    expected?"true":"false",next?"true":"false",Read,Write);
            }
            finally{OfficeCom.Release(view);OfficeCom.Release(window);}
        });
}
