"""Local MCP handshake/tool-list smoke test. Does not require Office to be open."""
import json
import os
import pathlib
import platform
import queue
import re
import subprocess
import sys
import threading

ROOT = pathlib.Path(__file__).resolve().parents[1]
PROJECT = ROOT / "src" / "MSMCP" / "MSMCP.csproj"
COMMAND = ["dotnet", "run", "--no-build", "--configuration", "Release", "--project", str(PROJECT)]

def main():
    environment = os.environ.copy()
    # The handshake test must not inherit permission to read personal files.
    environment.pop("MSMCP_ALLOWED_FILES", None)
    environment.pop("MSMCP_ENABLE_WRITES", None)
    environment.pop("MSMCP_ENABLE_FILE_IO", None)
    environment.pop("MSMCP_ALLOWED_ASSETS", None)
    environment.pop("MSMCP_ALLOWED_NEW_FILES", None)
    environment.pop("MSMCP_ALLOWED_TEMPLATES", None)
    environment.pop("MSMCP_ENABLE_UNDO_REDO", None)
    environment.pop("MSMCP_ENABLE_MAIL_MERGE", None)
    environment.pop("MSMCP_ALLOWED_MERGE_SOURCES", None)
    environment.pop("MSMCP_ALLOWED_THEMES", None)
    environment.pop("MSMCP_ALLOWED_ICONS", None)
    environment.pop("MSMCP_ENABLE_CUSTOM_XML", None)
    environment.pop("MSMCP_ENABLE_BUILDING_BLOCKS", None)
    environment.pop("MSMCP_ENABLE_CHART_DATA", None)
    environment.pop("MSMCP_ENABLE_PROTECTION", None)
    environment.pop("MSMCP_ENABLE_PRINTING", None)
    environment.pop("MSMCP_EXPORT_DIRECTORY", None)
    environment.pop("MSMCP_ENABLE_TRANSLATION_NETWORK", None)
    environment.pop("MSMCP_AZURE_TRANSLATOR_KEY", None)
    environment.pop("MSMCP_AZURE_TRANSLATOR_REGION", None)
    environment.pop("MSMCP_ENABLE_LOCAL_GRAMMAR", None)
    environment.pop("MSMCP_ENABLE_IMAGE_REENCODE", None)
    environment.pop("MSMCP_ENABLE_RECOVERY_IO", None)
    environment.pop("MSMCP_ALLOWED_RECOVERY_FILES", None)
    environment.pop("MSMCP_ENABLE_CLIPBOARD_IO", None)
    environment.pop("MSMCP_ENABLE_SIGNATURE_IO", None)
    environment.pop("MSMCP_ENABLE_NATIVE_UI", None)
    environment.pop("MSMCP_ENABLE_RECOVERY_PATH_DISCLOSURE", None)
    proc = subprocess.Popen(COMMAND, cwd=ROOT, env=environment, stdin=subprocess.PIPE,
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                            text=True, encoding="utf-8", bufsize=1)
    responses = queue.Queue()

    def read_stdout():
        for line in proc.stdout:
            try:
                responses.put(json.loads(line))
            except json.JSONDecodeError:
                responses.put({"invalid_stdout": line.strip()})

    threading.Thread(target=read_stdout, daemon=True).start()
    threading.Thread(target=lambda: proc.stderr.read(), daemon=True).start()

    def send(message):
        proc.stdin.write(json.dumps(message, separators=(",", ":")) + "\n")
        proc.stdin.flush()

    def response(ident):
        for _ in range(20):
            msg = responses.get(timeout=15)
            if "invalid_stdout" in msg:
                raise AssertionError("Non-JSON-RPC text on stdout: " + msg["invalid_stdout"])
            if msg.get("id") == ident:
                if "error" in msg:
                    raise AssertionError(str(msg["error"]))
                return msg["result"]
        raise AssertionError("No response")

    try:
        send({"jsonrpc": "2.0", "id": 1, "method": "initialize",
              "params": {"protocolVersion": "2025-06-18",
                         "capabilities": {},
                         "clientInfo": {"name": "msmcp-local-smoke", "version": "0.1.0"}}})
        response(1)
        send({"jsonrpc": "2.0", "method": "notifications/initialized"})
        send({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
        listing = response(2)
        tools = listing["tools"]
        normalized = {re.sub("[^a-z0-9]", "", x["name"].lower()) for x in tools}
        required = {
            "officelistapplications", "officelistdocuments", "officereaddocument",
            "officesetexcelcell", "officereplacewordparagraph",
            "officereplacepowerpointshapetext", "officeundolastedit",
            "wordoverview", "wordreadtextspan", "wordlistparagraphs",
            "wordlisttables", "wordreadtablecell", "wordlistsections",
            "wordliststyles", "wordlistbookmarks", "wordlistfields",
            "wordlistcomments", "wordlistrevisions", "wordlistcontentcontrols",
            "wordlisttoc", "wordreadheaderfooter", "wordinspectstyle",
            "wordsetfont", "wordsetparagraphformat", "wordsetparagraphstyle",
            "wordsettablecelltext", "wordinserttableatend", "wordexportpdf",
            "wordstatistics", "wordinsertfootnote", "wordinsertendnote",
            "wordinserthttpshyperlink", "worddeletebookmark", "wordinserttocatstart",
            "wordinspecttable", "wordappendtablerow", "wordappendtablecolumn",
            "wordsettablestyle", "wordinspectinlineshape",
            "wordinspectfloatingshape", "wordsetfloatingshapealttext",
            "wordresizeinlineshapewidth", "wordcreateparagraphstyle",
            "wordsetcustomparagraphstylefont", "wordinspecttablerow",
            "wordinspecttablecolumn", "wordsettablerowheight",
            "wordsettablecolumnwidth", "wordsetfirstrowrepeatheader",
            "wordlistparagraphtabstops", "wordsetparagraphshadingcolor",
            "wordaddparagraphtabstop", "wordinspecttablecellformatting",
            "wordsettablecellshadingcolor", "wordsettablecellborderstyle",
            "wordsetparagraphborderlinestyle", "wordrenamecustomparagraphstyle",
            "wordinsertpagenumberfield", "wordreaddocumentproperties",
            "wordreaddocumentprotection", "wordupdatesafefields",
            "wordinsertsafefield", "wordunlinkfield",
            "wordsetsectionheaderfootermode",
            "wordsetheaderfooterlinktoprevious", "wordsettableautofitbehavior",
            "wordsetrangehighlightcolor", "wordsetfontstrikethrough",
            "wordsetfontdoublestrikethrough", "wordsetfontsuperscript",
            "wordsetfontsubscript", "wordsetfontcharacterspacing",
            "wordsetfontscaling", "wordsetfontsmallcaps",
            "wordsetfontallcaps", "wordseteastasianfont",
            "wordfindtextwithwildcards", "wordreplacealloccurrences",
            "wordinserttextbefore", "wordinserttextafter",
            "worddeleteselectedtext", "wordselectcursorrange",
            "wordsplitparagraph", "wordmergeparagraphs",
            "wordinsertpagebreak", "wordinsertsectionbreak",
            "wordsetsectionverticalalignment", "wordsetsectionstartmode",
            "wordsetsectioncolumncount",
            "wordsetviewprintlayout", "wordsetviewoutline",
            "wordsetviewdraft", "wordsetshowformattingmarks",
            "wordsetshowfieldcodes", "wordsetparagraphreadingdirection",
            "wordsetrangeproofinglanguage", "wordsetpagegutter",
            "wordinsertunicodesymbol", "wordremovehyperlink",
            "wordadjustlistlevel", "wordrestartnumbering",
            "wordinsertrichtextcontrol", "wordinsertplaintextcontrol",
            "wordinsertdatecontrol", "wordinsertdropdowncontrol",
            "wordsetcontentcontroltitletag", "wordsetcontentcontrollocks",
            "worddeletecomment", "wordinspectreviewerinfo",
            "wordsavedocument", "wordinsertinlinepicture",
            "wordmergeadjacentcells", "wordconverttexttoequation",
            "wordopendocument", "wordcreatedocument",
            "wordclosesaveddocument", "wordcopysaveddocument",
            "wordsaveasnewdocx",
            "wordinspecttablesnapshot", "worddeletetable",
            "worddeletetablerow", "worddeletetablecolumn",
            "wordsplittablecell",
            "wordinserttableatposition", "wordsetpapersizepreset",
            "wordinserttextbox", "wordsettextboxtext",
            "wordsetfloatingshapewrap",
            "wordrevisionsnapshot",
            "wordacceptselectedrevision",
            "wordrejectselectedrevision",
            "wordacceptallrevisions",
            "wordrejectallrevisions",
            "wordcleardirectcharacterformatting",
            "wordapplycharacterstyle",
            "wordsetparagraphbulletornumbering",
            "wordconvertequationdisplay",
            "wordinspectproofingerrors",
            "wordspellingsuggestions",
            "wordsetinlinepicturecrop",
            "wordmovefloatingshape",
            "wordinsertbasicshape",
            "wordsetshapergbcolor",
            "wordlistdocumentvariables",
            "wordsetdocumentvariable",
            "wordadddocumentvariable",
            "wordprintonecopy",
            "wordshowprintpreview",
            "wordinserttablecaption",
            "wordexportxps", "wordduplicateformattedtext",
            "wordconverttabletotext", "wordconverttexttotable",
            "wordinsertbookmarkcrossreference",
            "wordlistcrossreferencetargets",
            "wordinsertcrossreferencetotarget",
            "wordinserttableoffigures",
            "wordmarkindexentry",
            "wordinsertalphabeticindex",
            "wordsorttablebycolumn",
            "wordsetcustomstylebase",
            "wordcontinuepreviouslist",
            "wordconfiguresectionlinenumbering", "wordreadabilitystatistics",
            "wordreplaceinlinepicture",
            "worddeletecustomstyle", "wordsetsectioncolumnlayout",
            "wordsetsectionpageborder", "wordcompareopendocuments",
            "wordlistlegacyformfields", "wordinsertlegacycheckbox",
            "wordinsertlegacytextinput", "wordsetlegacycheckboxstate",
            "wordinspectcompatibilitymode",
            "wordinspectrangeproofinglanguage",
            "wordinspectpermissionstatus",
            "wordinspectprivacymetadata",
            "wordthesaurussuggestions",
            "wordsetlegacytextinputresult",
            "wordinspectlegacytextinputoptions",
            "wordsetlegacytextinputdefault",
            "wordinspectlistlevelindents", "wordsetlistlevelindents", "wordsetnavigationpane",
            "wordreplaceequationexpression",
            "wordinspectdocumentlisttemplates",
            "wordinspectdocumentlistlevel",
            "wordcreateoutlinelisttemplate",
            "wordapplydocumentlisttemplate",
            "wordsetlistlevelnumberformat",
            "wordsetlistlevelnumberstyle",
            "wordsetlistleveltrailingcharacter",
            "wordsetlistlevelstartat",
            "wordsetlistleveltabposition",
            "wordsetlistlevelnumberalignment",
            "wordinspectcontentcontroloptions",
            "wordaddcontentcontroloption",
            "wordrenamecontentcontroloption",
            "wordsetcontentcontroloptionvalue",
            "worddeletecontentcontroloption",
            "wordclearcontentcontroloptions",
            "wordselectcontentcontroloption",
            "wordmovecontentcontroloptionup",
            "wordmovecontentcontroloptiondown",
            "wordinspectadvancedcontrolsettings",
            "wordsetcontentcontrolappearance",
            "wordsetcontentcontrolcolor",
            "wordsetdatecontroldisplayformat",
            "wordsetdatecontrolstorageformat",
            "wordsetdatecontrollocale",
            "wordlistnativecharts",
            "wordinspectnativeinlinechart",
            "wordinspectnativefloatingchart",
            "wordinsertnativeinlinechart",
            "wordinsertnativefloatingchart",
            "wordsetnativecharttype",
            "wordsetnativechartstyle",
            "wordsetnativecharttitlevisibility",
            "wordsetnativecharttitletext",
            "wordsetnativechartlegendvisibility",
            "wordsetnativechartlegendposition",
            "wordsetnativechartplotby",
            "wordlistcommentthreads",
            "wordinspectcommentthread",
            "wordreplytocommentthread",
            "wordsetcommentthreaddone",
            "wordinspectattachedtemplate",
            "wordlistattachedtemplateautotext",
            "wordattachlocaldotx",
            "wordinspectviewvisibility",
            "wordsetviewshowbookmarks",
            "wordsetviewshowhiddentext",
            "wordauditinlinepicturealttext",
            "wordsetinlinepicturealttext",
            "wordauditfloatingshapealttext",
            "wordsetfloatingshapealttext",
            "wordinspectdocumentnormalstyle",
            "wordinspectmailmergeconfiguration",
            "wordinspectcontentcontrolvalidity",
            "wordinspectactivetheme",
            "wordapplyinstalledtheme",
            "wordinspectfinalstatus",
            "wordmarkdocumentfinal",
            "wordundoredosnapshot",
            "wordundolastaction",
            "wordredolastaction",
            "wordsetdocumentnormalfontname",
            "wordsetdocumentnormalfontsize",
            "wordaddrubyphoneticguide",
            "wordlistsmartartlayouts",
            "wordinspectinlinesmartart",
            "wordinsertinlinesmartart",
            "wordsetsmartartnodetext",
            "wordinspectmergeready",
            "wordattachlocalcsvmergesource",
            "wordmergecsvtonewdocument",
            "wordsettwolinesinone",
            "wordgrouptwofloatingshapes",
            "wordinsertnestedtable",
            "wordapplylocaldocumenttheme",
            "wordapplyquickstyleset",
            "wordinspectembeddedchartcell",
            "wordsetembeddedchartcellnumber",
            "wordlistbibliographysources",
            "wordinsertexistingbibliographycitation",
            "wordenforcelocalpasswordprotection",
            "wordremovelocalpasswordprotection",
            "wordmoveformattedtextspan", "wordsettextanimation",
            "wordapplyheadingnumbering",
            "wordcombineopendocumentstonew",
            "wordinsertprimaryheadertextwatermark",
            "wordinsertprimaryheaderimagewatermark",
            "wordinsertsanitizedsvgicon",
            "wordlistdocumentcustomxmlparts", "wordadddocumentcustomxmlpart",
            "wordbindcontroltocustomxmlpart", "wordlistattachedbuildingblocks",
            "wordinsertattachedbuildingblock"
        }
        missing = required - normalized
        assert not missing, f"Missing tools: {sorted(missing)}"
        # Compare the MCP server's actual registration with every Word method in
        # the current source tree, not a stale historical hard-coded tool count.
        source_dir = ROOT / "src" / "MSMCP"
        source_methods = [
            name
            for path in sorted(source_dir.glob("Word*.cs"))
            for name in re.findall(
                r"public static string\s+(Word\w+)\s*\(",
                path.read_text(encoding="utf-8"))
        ]
        assert len(source_methods) == 313, (
            f"Expected 313 Word source methods, found {len(source_methods)}")
        word_names = {re.sub("[^a-z0-9]", "", name.lower())
                      for name in source_methods}
        assert len(word_names) == len(source_methods), (
            "Word source method names collide after MCP normalization")
        baseline_names = {
            "officelistapplications", "officelistdocuments", "officereaddocument",
            "officesetexcelcell", "officereplacewordparagraph",
            "officereplacepowerpointshapetext", "officeundolastedit",
        }
        expected_names = word_names | baseline_names
        assert len(expected_names) == 320, (
            f"Expected 320 unique tools, calculated {len(expected_names)}")
        assert len(tools) == len(normalized), (
            "MCP returned duplicate tool names after normalization")
        missing_names = expected_names - normalized
        unexpected_names = normalized - expected_names
        assert not missing_names and not unexpected_names, (
            f"MCP registration mismatch: missing={sorted(missing_names)}, "
            f"unexpected={sorted(unexpected_names)}")
        assert len(tools) == 320, f"Unexpected tools exposed: {len(tools)}"
        if platform.system() == "Windows":
            # Must deny document discovery when the user has allowed no files.
            list_name = next(x["name"] for x in tools
                             if re.sub("[^a-z0-9]", "", x["name"].lower()) ==
                             "officelistdocuments")
            send({"jsonrpc": "2.0", "id": 3, "method": "tools/call",
                  "params": {"name": list_name, "arguments": {"application": "word"}}})
            denied = response(3)
            assert "scope_required" in json.dumps(denied), (
                "Document discovery was not denied without an allowlist")
        # Write tools must refuse even on machines without Office when the
        # local process has not opted into writes.
        edit_name = next(x["name"] for x in tools
                         if re.sub("[^a-z0-9]", "", x["name"].lower()) ==
                         "officeundolastedit")
        send({"jsonrpc": "2.0", "id": 4, "method": "tools/call",
              "params": {"name": edit_name, "arguments": {}}})
        denied_write = response(4)
        assert "write_disabled" in json.dumps(denied_write), (
            "Undo must fail closed with writes disabled")
        word_edit = next(x["name"] for x in tools
                         if re.sub("[^a-z0-9]", "", x["name"].lower()) ==
                         "wordsettrackchanges")
        send({"jsonrpc": "2.0", "id": 5, "method": "tools/call",
              "params": {"name": word_edit, "arguments": {
                  "documentIndex": 1,
                  "expectedDocumentName": "example.docx",
                  "expectedEnabled": False, "newEnabled": True
              }}})
        denied_word = response(5)
        assert "write_disabled" in json.dumps(denied_word), (
            "Word mutation must be refused by default")
        core_save = next(x["name"] for x in tools
                         if re.sub("[^a-z0-9]", "", x["name"].lower()) ==
                         "wordsavedocument")
        send({"jsonrpc": "2.0", "id": 6, "method": "tools/call",
              "params": {"name": core_save, "arguments": {
                  "documentIndex": 1, "expectedDocumentName": "example.docx",
                  "expectedSaved": False
              }}})
        core_denied = response(6)
        assert "write_disabled" in json.dumps(core_denied), (
            "Core save must be refused with writes disabled")
        file_tool_name = next(x["name"] for x in tools
                              if re.sub("[^a-z0-9]", "", x["name"].lower()) ==
                              "wordcreatedocument")
        send({"jsonrpc": "2.0", "id": 7, "method": "tools/call",
              "params": {"name": file_tool_name, "arguments": {
                  "fullPath": "C:\\\\MSMCP-Test\\\\never-created.docx", "initialText": "smoke"
              }}})
        denied_new = response(7)
        assert "file_io_disabled" in json.dumps(denied_new), (
            "File creation must be refused without BOTH explicit opt-ins")
        for ident, normalized_name, arguments in (
            (8, "wordprintonecopy", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "expectedPrinterName": "DO-NOT-PRINT", "expectedSaved": True
            }),
            (9, "wordacceptallrevisions", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "expectedRevisionCount": 1, "expectedRevisionHash": "A" * 64
            }),
            (10, "wordconverttabletotext", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "tableIndex": 1, "expectedRangeStart": 0,
                "expectedRows": 1, "expectedColumns": 2,
                "expectedTableTextSha256": "A" * 64
            }),
            (11, "wordexportxps", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "outputFileName": "must-not-export.xps"
            }),
            (12, "wordinsertbookmarkcrossreference", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "position": 0, "expectedLeftText": "",
                "expectedRightText": "", "bookmarkName": "Test"
            }),
            (13, "wordsorttablebycolumn", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "tableIndex": 1, "expectedRangeStart": 0,
                "expectedRows": 2, "expectedColumns": 2,
                "expectedTableTextSha256": "A" * 64, "sortColumn": 1
            }),
            (14, "wordsetcustomstylebase", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "styleName": "MyCustom", "expectedBaseStyleName": "Normal",
                "newBaseStyleName": "Heading 1"
            }),
            (15, "wordreplaceinlinepicture", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "imageIndex": 1, "expectedRangeStart": 0, "expectedRangeEnd": 1,
                "expectedWidthPt": 100.0, "expectedHeightPt": 80.0,
                "expectedAltText": "", "newAltText": "",
                "newImagePath": "C:\\MSMCP-Test\\fake.png"
            }),
            (16, "worddeletecustomstyle", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "styleName": "MyStyle", "expectedStyleType": 1,
                "expectedStyleCount": 100
            }),
            (17, "wordsetsectionpageborder", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "sectionIndex": 1, "side": "top",
                "expectedLineStyle": 0, "newLineStyle": 1
            }),
            (18, "wordcompareopendocuments", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "revisedDocumentIndex": 2,
                "expectedRevisedDocumentName": "another.docx"
            }),
            (19, "wordinsertlegacytextinput", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "position": 0, "expectedLeftText": "",
                "expectedRightText": "", "fieldName": "TestInput",
                "expectedFormFieldCount": 0
            }),
            (20, "wordsetlegacytextinputresult", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "fieldIndex": 1, "expectedFieldName": "TestInput",
                "expectedResult": "", "newResult": "x"
            }),
            (21, "wordsetlegacytextinputdefault", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "fieldIndex": 1, "expectedFieldName": "TestInput",
                "expectedDefault": "", "newDefault": "x"
            }),
            (22, "wordcreateoutlinelisttemplate", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "templateName": "TestOutline", "expectedTemplateCount": 0
            }),
            (23, "wordsetlistlevelnumberformat", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "templateIndex": 1, "expectedTemplateName": "TestOutline",
                "levelIndex": 1, "expectedFormat": "%1.",
                "newFormat": "%1)"
            }),
            (24, "wordaddcontentcontroloption", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "controlIndex": 1, "expectedControlId": "123",
                "expectedCount": 0,
                "expectedHash": "A" * 64,
                "newText": "Option", "newValue": "value"
            }),
            (25, "wordsetdatecontroldisplayformat", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "controlIndex": 1, "expectedId": "123",
                "expectedFormat": "M/d/yyyy", "newFormat": "yyyy-MM-dd"
            }),
            (26, "wordinsertnativeinlinechart", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "position": 0, "expectedLeftText": "", "expectedRightText": "",
                "expectedInlineShapeCount": 0, "chartType": 51
            }),
            (27, "wordreplytocommentthread", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "commentIndex": 1, "expectedAuthor": "Unknown",
                "expectedRootText": "test", "expectedReplyCount": 0,
                "expectedScopeStart": 0, "replyText": "test reply"
            }),
            (28, "wordattachlocaldotx", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "expectedAttachedTemplatePath": "C:\\Templates\\Original.dotx",
                "newTemplatePath": "C:\\Templates\\New.dotx"
            }),
            (29, "wordsetviewshowhiddentext", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "expectedVisible": False, "newVisible": True
            }),
            (30, "wordsetinlinepicturealttext", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "imageIndex": 1, "expectedStart": 0, "expectedEnd": 1,
                "expectedType": 3, "expectedAltText": "",
                "newAltText": "A test diagram"
            }),
            (31, "wordsetfloatingshapealttextbyanchorstart", {
                "documentIndex": 1, "expectedDocumentName": "example.docx",
                "shapeIndex": 1, "expectedShapeName": "Shape1",
                "expectedAnchorStart": 0, "expectedAltText": "",
                "newAltText": "A test shape"
            })
        ):
            chosen_name = next(x["name"] for x in tools
                               if re.sub("[^a-z0-9]", "", x["name"].lower()) ==
                               normalized_name)
            send({"jsonrpc": "2.0", "id": ident, "method": "tools/call",
                  "params": {"name": chosen_name, "arguments": arguments}})
            denied = response(ident)
            assert "write_disabled" in json.dumps(denied), (
                normalized_name + " must refuse without local write opt-in")
        print("PASS: MCP handshake, 320 tools (313 Word + 7 Office), read and write default-deny")
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait()

if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print("FAIL:", exc, file=sys.stderr)
        raise SystemExit(1)
