using System.ComponentModel;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Local CSV mail merge only, no emails, printer jobs, database connections
/// or arbitrary SQL. The output always opens as a new unsaved Word document.
/// </summary>
[McpServerToolType]
public static class WordLocalMailMergeTools
{
    private static string Json(object x)=>JsonSerializer.Serialize(x);

    private static string? AllowedCsv(string? input)
    {
        if(string.IsNullOrWhiteSpace(input)||!Path.IsPathFullyQualified(input)||
            input.StartsWith(@"\\",StringComparison.Ordinal)||
            !string.Equals(Path.GetExtension(input),".csv",StringComparison.OrdinalIgnoreCase))
            return null;
        try
        {
            string full=Path.GetFullPath(input);
            var file=new FileInfo(full);
            if(!file.Exists||file.Length is <=0 or >2_000_000 ||
                (file.Attributes & FileAttributes.ReparsePoint)!=0)
                return null;
            string dir=Path.GetDirectoryName(full)!;
            if((new DirectoryInfo(dir).Attributes & FileAttributes.ReparsePoint)!=0)
                return null;
            string? configured=Environment.GetEnvironmentVariable("MSMCP_ALLOWED_MERGE_SOURCES");
            if(string.IsNullOrWhiteSpace(configured))return null;
            return configured.Split('|',StringSplitOptions.RemoveEmptyEntries)
                .Select(p=>p.Trim()).Any(p=>Path.IsPathFullyQualified(p) &&
                    string.Equals(Path.GetFullPath(p),full,StringComparison.OrdinalIgnoreCase))
                ?full:null;
        }
        catch{return null;}
    }

    [McpServerTool, Description(
        "Inspect mail-merge main document state, destination and source record " +
        "count (max 10,000). Read-only, does not connect to data sources.")]
    public static string WordInspectMergeReady(int documentIndex,string expectedDocumentName)=>
        WordContext.Read(documentIndex,expectedDocumentName,d=>
        {
            object? mm=null,source=null;
            try
            {
                mm=d.MailMerge;
                dynamic m=mm;
                int state=(int)m.State;
                int? count=null;string? sourceName=null;
                if(state is 2 or 3 or 4)
                {
                    try
                    {
                        source=m.DataSource;
                        count=(int)((dynamic)source).RecordCount;
                        sourceName=WordContext.Short(Convert.ToString(((dynamic)source).Name),300);
                    }
                    catch { /* source unavailable; refuse use in execute tool */ }
                }
                return Json(new {state, mainType=(int)m.MainDocumentType,
                    destination=(int)m.Destination, sourceName, recordCount=count,
                    note="This is Word's existing connection, not a verified safe CSV. Execution requires exact source allowlist."});
            }
            finally {OfficeCom.Release(source);OfficeCom.Release(mm);}
        });

    [McpServerTool, Description(
        "Attach a specific local allowlisted CSV to Word mail-merge main document. " +
        "Requires MSMCP_ENABLE_MAIL_MERGE=1, MSMCP_ALLOWED_MERGE_SOURCES exact path, " +
        "source file SHA-256 verification, native confirmation; may invoke " +
        "Word's data-import UI. No network/SQL or automatic save.")]
    public static string WordAttachLocalCsvMergeSource(int documentIndex,string expectedDocumentName,
        string csvFilePath,int expectedMergeState)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            string? source=AllowedCsv(csvFilePath);
            if(source is null||Environment.GetEnvironmentVariable("MSMCP_ENABLE_MAIL_MERGE")!="1")
                return WordContext.Error("source_disabled","Mail merge requires exact CSV whitelist and explicit feature opt-in.");
            object? mm=null;
            try
            {
                mm=d.MailMerge;
                dynamic merge=mm;
                if((int)merge.State!=expectedMergeState ||
                    expectedMergeState is not (0 or 1))
                    return WordContext.Error("existing_source","Only a normal/unconnected main document may attach a new source.");
                string hash=Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(source)));
                bool Matches()=> (int)merge.State==expectedMergeState &&
                    AllowedCsv(source)==source &&
                    Environment.GetEnvironmentVariable("MSMCP_ENABLE_MAIL_MERGE")=="1" &&
                    Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(source)))==hash;
                string path=(string)d.FullName;
                if(!WordContext.Approve("Attach local CSV to Word mail merge",
                    expectedDocumentName,"No connected merge source",
                    "Read ONLY this CSV: "+source+" (Word may show data import dialogs)"))
                    return WordContext.Error("cancelled","CSV attach declined.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Document/CSV content or permission changed.");
                try
                {
                    merge.MainDocumentType=0; // wdFormLetters
                    merge.OpenDataSource(Name:source,
                        ConfirmConversions:false,ReadOnly:true,LinkToSource:false,
                        AddToRecentFiles:false);
                    return Json(new {status=(int)merge.State==2?"attached_unverified":"invoked_unverified",
                        state=(int)merge.State,saved=false,
                        note="Word may maintain a data connection and show import UI; inspect source/fields manually."});
                }
                catch{return WordContext.Error("partial_failure",
                    "Word may have partially attached the CSV. Inspect Mail Merge setup before retrying.");}
            }
            finally{OfficeCom.Release(mm);}
        });

    [McpServerTool, Description(
        "Execute existing Word mail merge into a NEW UNSAVED document, never email " +
        "or printer. Allows first 1–10 records only. Requires currently attached " +
        "allowlisted CSV, source hash, explicit opt-in and native confirmation.")]
    public static string WordMergeCsvToNewDocument(int documentIndex,string expectedDocumentName,
        string expectedSourcePath,int expectedRecordCount,int firstRecord,int lastRecord,
        string expectedCsvSha256)=>
        WordContext.Write(documentIndex,expectedDocumentName,(ct,d)=>
        {
            if(Environment.GetEnvironmentVariable("MSMCP_ENABLE_MAIL_MERGE")!="1"||
                AllowedCsv(expectedSourcePath) is not string source ||
                expectedRecordCount is <1 or >10000 ||
                firstRecord is <1 or >10000 || lastRecord<firstRecord ||
                lastRecord-firstRecord>=10 ||
                expectedCsvSha256 is not {Length:64}||
                !expectedCsvSha256.All(c=>c is >= '0' and <= '9' or >= 'A' and <= 'F'))
                return WordContext.Error("invalid_merge","Use 1–10 records and an exact verified allowlisted local CSV.");
            object? mm=null,data=null,app=null;
            try
            {
                mm=d.MailMerge;dynamic m=mm;
                app=d.Application;
                if((int)m.State!=2)
                    return WordContext.Error("merge_not_ready","Word mail merge must have a connected source.");
                data=m.DataSource;dynamic ds=data;
                int originalFirst=(int)ds.FirstRecord,originalLast=(int)ds.LastRecord,
                    originalDestination=(int)m.Destination;
                int docsBefore=(int)((dynamic)app).Documents.Count;
                bool Matches()
                {
                    try
                    {
                        string actual=(string)ds.Name;
                        return (int)m.State==2 &&
                            string.Equals(Path.GetFullPath(actual),source,
                                StringComparison.OrdinalIgnoreCase) &&
                            (int)ds.RecordCount==expectedRecordCount &&
                            (int)ds.FirstRecord==originalFirst &&
                            (int)ds.LastRecord==originalLast &&
                            (int)m.Destination==originalDestination &&
                            Environment.GetEnvironmentVariable("MSMCP_ENABLE_MAIL_MERGE")=="1" &&
                            AllowedCsv(source)==source &&
                            Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(source)))==expectedCsvSha256;
                    }
                    catch{return false;}
                }
                if(!Matches())return WordContext.Error("edit_conflict","Merge data source/record selection changed.");
                string path=(string)d.FullName;
                if(!WordContext.Approve("EXECUTE LOCAL CSV mail merge",
                    expectedDocumentName+" records "+firstRecord+"–"+lastRecord,
                    "Original document + connected local CSV",
                    "Generate NEW UNSAVED Word document, NOT email/print; original file not saved"))
                    return WordContext.Error("cancelled","User declined merge.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,expectedDocumentName,path)||!Matches())
                    return WordContext.Error("scope_changed","Merge source, file bytes or document changed.");
                try
                {
                    ds.FirstRecord=firstRecord;
                    ds.LastRecord=lastRecord;
                    m.Destination=0; // wdSendToNewDocument, not printer/email
                    m.Execute(Pause:false);
                    return Json(new {
                        status=(int)((dynamic)app).Documents.Count>docsBefore
                            ?"created_unverified":"invoked_unverified",
                        createdNewWordDocument=true,originalSavedByMsmcp=false,
                        note="Output remains unsaved, outside allowlist. Verify every merged record before saving."});
                }
                catch{return WordContext.Error("partial_failure",
                    "Word may have created a partial merged document. Inspect open Word windows.");}
                finally
                {
                    try
                    {
                        ds.FirstRecord=originalFirst;ds.LastRecord=originalLast;
                        m.Destination=originalDestination;
                    }
                    catch { /* Original merge settings may require manual restoration. */ }
                }
            }
            finally{OfficeCom.Release(app);OfficeCom.Release(data);OfficeCom.Release(mm);}
        });
}
