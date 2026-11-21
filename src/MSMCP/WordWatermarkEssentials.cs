using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Header-layer watermark insertion, first section primary header only.
/// Requires explicit consent and old header shapes count; never saves DOCX.</summary>
[McpServerToolType]
public static class WordWatermarkEssentials
{
    private static string Json(object x)=>JsonSerializer.Serialize(x);

    [McpServerTool, Description(
        "Insert one WordArt TEXT watermark in a selected section's PRIMARY header. " +
        "Requires exact existing header shape count, native approval and " +
        "unlinked header; limited to a plain short text.")]
    public static string WordInsertPrimaryHeaderTextWatermark(int documentIndex,
        string expectedDocumentName,int sectionIndex,int expectedHeaderShapeCount,
        string watermarkText) =>
        Add(documentIndex,expectedDocumentName,sectionIndex,
            expectedHeaderShapeCount,watermarkText,false,"");

    [McpServerTool, Description(
        "Insert one embedded PNG/JPG IMAGE watermark in a section's PRIMARY " +
        "header from MSMCP_ALLOWED_ASSETS. Requires image hash, exact header " +
        "shape count, native consent and an unlinked header.")]
    public static string WordInsertPrimaryHeaderImageWatermark(int documentIndex,
        string expectedDocumentName,int sectionIndex,int expectedHeaderShapeCount,
        string imagePath) =>
        Add(documentIndex,expectedDocumentName,sectionIndex,
            expectedHeaderShapeCount,"",true,imagePath);

    private static string Add(int index,string name,int sectionIndex,
        int expectedCount,string watermark,bool image,string imagePath) =>
        WordContext.Write(index,name,(ct,d) =>
        {
            if(sectionIndex is <1 or >100||sectionIndex>(int)d.Sections.Count||
                expectedCount is <0 or >200 ||
                (!image&&(string.IsNullOrWhiteSpace(watermark)||watermark.Length>60 ||
                    watermark.IndexOfAny(new[]{'\r','\n','\a','\0'})>=0)))
                return WordContext.Error("invalid_watermark","Select a primary header and 1–60 plain text watermark.");
            string? approved=null,hash=null;
            if(image)
            {
                if(!WordCoreTools.ApprovedImagePath(imagePath,out string path))
                    return WordContext.Error("image_not_allowed","Use exact local PNG/JPG asset allowlist.");
                approved=path;
                hash=WordCoreTools.ImageHash(path);
                if(hash is null)return WordContext.Error("image_invalid","Image cannot be securely read.");
            }
            object? section=null,headers=null,header=null,shapes=null,added=null;
            try
            {
                section=d.Sections.Item(sectionIndex);
                headers=((dynamic)section).Headers;
                header=((dynamic)headers).Item(1); // wdHeaderFooterPrimary
                dynamic h=header;
                if((bool)h.LinkToPrevious)
                    return WordContext.Error("linked_header","Refuse a header linked to previous section.");
                shapes=h.Shapes;
                dynamic collection=shapes;
                bool Matches()
                {
                    try
                    {
                        return (int)collection.Count==expectedCount &&
                            !(bool)h.LinkToPrevious &&
                            (!image||(approved is not null &&
                                WordCoreTools.ApprovedImagePath(approved,out _) &&
                                WordCoreTools.ImageHash(approved)==hash));
                    }
                    catch{return false;}
                }
                if(!Matches())return WordContext.Error("edit_conflict","Header or image changed.");
                string docPath=(string)d.FullName;
                if(!WordContext.Approve(image?"Insert image watermark":"Insert text watermark",
                    "section "+sectionIndex+" primary header",
                    expectedCount+" existing header shapes",
                    image?approved!:watermark))
                    return WordContext.Error("cancelled","User declined watermark.");
                ct.ThrowIfCancellationRequested();
                if(!WordContext.IsWritableTarget(d,name,docPath)||!Matches())
                    return WordContext.Error("scope_changed","Header/image/document changed during approval.");
                try
                {
                    if(image)
                        added=collection.AddPicture(FileName:approved,LinkToFile:false,
                            SaveWithDocument:true,Left:120f,Top:230f,
                            Width:250f,Height:180f);
                    else
                        added=collection.AddTextEffect(PresetTextEffect:1,
                            Text:watermark,FontName:"Arial",FontSize:48f,
                            FontBold:0,FontItalic:0,Left:120f,Top:230f);
                    dynamic sh=added;
                    sh.Rotation=315f;
                    sh.WrapFormat.Type=3; // wdWrapNone, background behavior must be visually checked
                    return Json(new {status=(int)collection.Count==expectedCount+1?
                        "created_unverified":"verification_failed",
                        saved=false,sectionIndex,
                        note="Watermark may not display/print identically in every Word section. Inspect page layout."});
                }
                catch
                {
                    return WordContext.Error("partial_failure",
                        "Watermark shape may already exist; inspect Word header before retrying.");
                }
            }
            finally
            {
                OfficeCom.Release(added);OfficeCom.Release(shapes);
                OfficeCom.Release(header);OfficeCom.Release(headers);
                OfficeCom.Release(section);
            }
        });
}
