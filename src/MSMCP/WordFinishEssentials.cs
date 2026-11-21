using System.ComponentModel;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Scoped Word-native features. Every mutation requires the existing
/// document allowlist, local consent, and a fresh precondition check.
/// </summary>
[McpServerToolType]
public static class WordFinishEssentials
{
    private static string Json(object v) => JsonSerializer.Serialize(v);
    private static string Hash(string t) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(t)));

    [McpServerTool, Description(
        "Read current Word document's active theme name and display name. Read-only.")]
    public static string WordInspectActiveTheme(int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
            Json(new { activeTheme = Convert.ToString(d.ActiveTheme),
                displayName = Convert.ToString(d.ActiveThemeDisplayName) }));

    [McpServerTool, Description(
        "Apply an installed Word theme from its exact short folder name, using " +
        "expected previous ActiveTheme and native permission. Never use arbitrary paths.")]
    public static string WordApplyInstalledTheme(int documentIndex, string expectedDocumentName,
        string expectedActiveTheme, string themeFolderName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct,d) =>
        {
            if (expectedActiveTheme is null || expectedActiveTheme.Length > 150 ||
                string.IsNullOrWhiteSpace(themeFolderName) ||
                themeFolderName.Length > 50 ||
                !themeFolderName.All(c => char.IsAsciiLetterOrDigit(c) || c == '-'))
                return WordContext.Error("invalid_theme", "Use a short installed Word theme folder name, no paths.");
            string path = (string)d.FullName;
            bool Matches() => Convert.ToString(d.ActiveTheme) == expectedActiveTheme;
            if (!Matches()) return WordContext.Error("edit_conflict", "Word theme changed.");
            if (!WordContext.Approve("Apply installed Word theme",
                expectedDocumentName, expectedActiveTheme,
                "Word built-in theme: " + themeFolderName + " (may reformat many elements)"))
                return WordContext.Error("cancelled", "Theme change declined.");
            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                return WordContext.Error("scope_changed", "Theme/document changed during approval.");
            try { d.ApplyTheme(themeFolderName); }
            catch { return WordContext.Error("theme_not_available", "Word rejected this theme; inspect document state."); }
            return Json(new { status="invoked_unverified",
                activeTheme=Convert.ToString(d.ActiveTheme),saved=false,
                note="Inspect actual theme palette and font changes in Word; installed theme may vary." });
        });

    [McpServerTool, Description(
        "Read whether Word regards document as Final. Read-only.")]
    public static string WordInspectFinalStatus(int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
            Json(new { isFinal = (bool)d.Final, readOnly = (bool)d.ReadOnly }));

    [McpServerTool, Description(
        "Mark an editable .docx as Final, requiring old false state and native " +
        "approval. Word may mark the result read-only; source DOCX is not saved.")]
    public static string WordMarkDocumentFinal(int documentIndex, string expectedDocumentName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct,d) =>
        {
            if ((bool)d.Final) return Json(new { status="unchanged",isFinal=true });
            string path = (string)d.FullName;
            if (!WordContext.Approve("Mark Word document FINAL",expectedDocumentName,
                "Final = false","Final = true; Word may prevent subsequent edits"))
                return WordContext.Error("cancelled", "User declined Final flag.");
            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(d,expectedDocumentName,path) ||
                (bool)d.Final) return WordContext.Error("scope_changed", "Document or Final state changed.");
            d.Final = true;
            return Json(new { status=(bool)d.Final?"applied":"verification_failed",
                saved=false, note="Final can make the document read-only; save manually after visual review." });
        });

    [McpServerTool, Description(
        "Read full main-story text SHA-256 and bounded length before a guarded " +
        "one-step Undo/Redo. No document text is returned.")]
    public static string WordUndoRedoSnapshot(int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName,d =>
        {
            object? content=null;
            try
            {
                content=d.Content;
                string text=(string)((dynamic)content).Text;
                if (text.Length>200_000) return WordContext.Error("too_large","Undo/redo guard limited to 200,000 chars.");
                return Json(new { textSha256=Hash(text),length=text.Length,
                    saved=(bool)d.Saved,
                    note="A text-only snapshot cannot identify prior undo actions or pure formatting edits." });
            }
            finally {OfficeCom.Release(content);}
        });

    [McpServerTool, Description(
        "Undo ONE action in the selected Word document. Requires exact current " +
        "text SHA-256 and separate MSMCP_ENABLE_UNDO_REDO=1 opt-in. Word's undo " +
        "history may contain unrelated actions. Native approval, no auto-save.")]
    public static string WordUndoLastAction(int documentIndex,string expectedDocumentName,
        string expectedTextSha256) =>
        UndoRedo(documentIndex,expectedDocumentName,expectedTextSha256,false);

    [McpServerTool, Description(
        "Redo ONE action in selected Word document, requiring current text " +
        "SHA-256 and explicit MSMCP_ENABLE_UNDO_REDO=1 plus native confirmation.")]
    public static string WordRedoLastAction(int documentIndex,string expectedDocumentName,
        string expectedTextSha256) =>
        UndoRedo(documentIndex,expectedDocumentName,expectedTextSha256,true);

    private static string UndoRedo(int index,string name,string hash,bool redo) =>
        WordContext.Write(index,name,(ct,d)=>
        {
            if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_UNDO_REDO")!="1")
                return WordContext.Error("undo_disabled","Set MSMCP_ENABLE_UNDO_REDO=1 explicitly.");
            if (hash is not {Length:64} ||
                !hash.All(c=>c is >= '0' and <= '9' or >= 'A' and <= 'F'))
                return WordContext.Error("invalid_hash","Provide exact current SHA-256 snapshot.");
            object? body=null,app=null,active=null;
            try
            {
                body=d.Content;app=d.Application;
                active=((dynamic)app).ActiveDocument;
                if (!string.Equals((string)((dynamic)active).FullName,(string)d.FullName,
                    StringComparison.OrdinalIgnoreCase))
                    return WordContext.Error("not_active_document","Selected document must be active in Word.");
                string path=(string)d.FullName;
                bool Matches()
                {
                    try
                    {
                        string t=(string)((dynamic)body).Text;
                        return t.Length<=200_000 && Hash(t)==hash &&
                            Environment.GetEnvironmentVariable("MSMCP_ENABLE_UNDO_REDO")=="1";
                    }
                    catch{return false;}
                }
                if(!Matches())return WordContext.Error("edit_conflict","Document text changed since snapshot.");
                if(!WordContext.Approve(redo?"REDO last Word action":"UNDO last Word action",
                    name,"Word Undo/Redo history is NOT inspectable by MSMCP",
                    "May change formatting or content not reflected by text hash; exactly one step"))
                    return WordContext.Error("cancelled","Undo/redo declined.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,name,path)||!Matches())
                    return WordContext.Error("scope_changed","Document or history conditions changed.");
                bool succeeded=redo?(bool)d.Redo(1):(bool)d.Undo(1);
                return Json(new {status=succeeded?"invoked_unverified":"no_action",
                    saved=false,redo,note="Inspect Word Undo history, formatting and content. A text hash cannot validate the global undo stack."});
            }
            finally {OfficeCom.Release(active);OfficeCom.Release(app);OfficeCom.Release(body);}
        });

    [McpServerTool, Description(
        "Change Normal paragraph style font name (not global Normal.dotm), " +
        "requiring exact old name and native confirmation; may reformat entire document.")]
    public static string WordSetDocumentNormalFontName(int documentIndex,
        string expectedDocumentName,string expectedFontName,string newFontName) =>
        ChangeNormal(documentIndex,expectedDocumentName,"name",expectedFontName,newFontName);

    [McpServerTool, Description(
        "Change document Normal paragraph style size in points. Exact old " +
        "size and native confirmation required; many paragraphs may reflow.")]
    public static string WordSetDocumentNormalFontSize(int documentIndex,
        string expectedDocumentName,double expectedPt,double newPt) =>
        ChangeNormal(documentIndex,expectedDocumentName,"size",F(expectedPt),F(newPt));

    private static string F(double n) => n.ToString("0.###",CultureInfo.InvariantCulture);

    private static string ChangeNormal(int index,string name,string property,string old,string next) =>
        WordContext.Write(index,name,(ct,d)=>
        {
            if(property=="name" &&
                (string.IsNullOrWhiteSpace(next)||next.Length>100||old is null||old.Length>100))
                return WordContext.Error("invalid_font","Font family must be short and non-empty.");
            if(property=="size" &&
                (!double.TryParse(old,NumberStyles.Float,CultureInfo.InvariantCulture,out double a)||
                 !double.TryParse(next,NumberStyles.Float,CultureInfo.InvariantCulture,out double b)||
                 !double.IsFinite(a)||!double.IsFinite(b)||a is < 6 or > 96||b is < 6 or > 96))
                return WordContext.Error("invalid_size","Normal font size must be 6-96 pt.");
            object? style=null,font=null;
            try
            {
                style=d.Styles.Item(-1);
                font=((dynamic)style).Font;
                dynamic f=font;
                string Read() => property=="name" ? (string)f.Name : F((double)f.Size);
                void Write()
                {
                    if(property=="name")f.Name=next;
                    else f.Size=(float)double.Parse(next,CultureInfo.InvariantCulture);
                }
                return WordContext.Apply(ct,(object)d,name,(string)d.FullName,
                    "Change document Normal font "+property,"Normal style (document-wide)",
                    old,next,Read,Write);
            }
            finally{OfficeCom.Release(font);OfficeCom.Release(style);}
        });

    [McpServerTool, Description(
        "Add an East Asian phonetic/ruby guide over an exact bounded Word text " +
        "span, using native Range.PhoneticGuide, requiring local consent.")]
    public static string WordAddRubyPhoneticGuide(int documentIndex,string expectedDocumentName,
        int start,string expectedText,string phoneticText) =>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(start<0||string.IsNullOrWhiteSpace(expectedText)||expectedText.Length>200||
                string.IsNullOrWhiteSpace(phoneticText)||phoneticText.Length>200||
                expectedText.IndexOfAny(new[]{'\r','\a','\n','\0'})>=0||
                phoneticText.IndexOfAny(new[]{'\r','\a','\n','\0'})>=0)
                return WordContext.Error("invalid_phonetics","Use up to 200 plain characters and a phonetic guide.");
            object? range=null,body=null;
            try
            {
                body=d.Content;
                if(start+expectedText.Length>=(int)((dynamic)body).End)
                    return WordContext.Error("invalid_range","Source includes final paragraph mark.");
                range=d.Range(start,start+expectedText.Length);
                dynamic r=range;
                bool Matches()=>(int)r.Start==start&&(string)r.Text==expectedText;
                if(!Matches())return WordContext.Error("edit_conflict","Text changed.");
                string path=(string)d.FullName;
                if(!WordContext.Approve("Add Word phonetic guide",
                    "range "+start+"–"+(start+expectedText.Length),
                    expectedText, "Ruby/phonetic guide: "+phoneticText))
                    return WordContext.Error("cancelled","User declined ruby.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Text/doc changed during approval.");
                r.PhoneticGuide(Text:phoneticText);
                return Json(new{status="invoked_unverified",saved=false,
                    note="Inspect East Asian phonetic guide positioning and visibility in Word."});
            }
            finally{OfficeCom.Release(body);OfficeCom.Release(range);}
        });
}
