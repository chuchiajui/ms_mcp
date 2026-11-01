# MSMCP

Local-first Model Context Protocol (MCP) bridge for Microsoft Word, Excel and PowerPoint.

**Status: v0.1 experimental.** The implementation has not yet passed Windows / Office acceptance testing.

MSMCP attaches to **already-running** Microsoft Office desktop applications in the current Windows user session, using COM. It does not create Office processes, open new files, run macros, or save changes. Document listing and previews are **denied by default** until you explicitly allow saved local files.

## Capabilities

| MCP tool | Function |
| --- | --- |
| OfficeListApplications | Detect whether Word, Excel and PowerPoint are accessible in this desktop session |
| OfficeListDocuments | List document names and 1-based indices for one Office application |
| OfficeReadDocument | Read bounded preview text from an explicitly selected document |

OfficeReadDocument(application, documentIndex, expectedDocumentName, maxItems)
requires the name returned from OfficeListDocuments. If the index now points
to a differently named document, it refuses to read it.

Previews are intentionally limited:

- Word: first 1–20 paragraphs, up to 500 characters per paragraph.
- Excel: first 1–20 worksheets, first 5 rows × 6 columns of each worksheet's used range.
- PowerPoint: first 1–20 slides, first 30 shapes per slide, up to 300 characters per text shape.
- Document lists: at most 100 names.

MSMCP v0.1 is **not** a general Office editor or a complete document export API.

## Requirements

- Windows 10/11 with a signed-in, interactive desktop session.
- Desktop Microsoft Word, Excel and/or PowerPoint installed (not Office web only).
- [.NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0).
- An MCP client with stdio server support.
- Python 3 only for the optional local protocol smoke test.

## Local document allowlist (required)

MSMCP will **not list or read any document contents** until you configure MSMCP_ALLOWED_FILES with exact, absolute Windows paths to saved local files. Separate paths with a vertical bar (|). The configuration is read by the MSMCP process, not by Office. Unsaved documents and cloud URLs are not supported.

PowerShell example (replace with your own non-sensitive test files):

~~~powershell
$env:MSMCP_ALLOWED_FILES = 'C:\test\demo.docx|C:\test\sample.xlsx|C:\test\slides.pptx'
~~~

For your MCP client, set the same variable in the server's supported environment configuration (do **not** use a system-wide variable if you only intend to grant this MCP server access).

Only allow documents you intend to expose to the AI client. Do not assume that "read-only" prevents the AI client from seeing and transmitting the returned content.

## Local build (NO GitHub Actions)

Open PowerShell at the repository root:

~~~powershell
dotnet restore .\src\MSMCP\MSMCP.csproj
dotnet build .\src\MSMCP\MSMCP.csproj -c Release
.\scripts\verify.ps1
~~~

This builds and verifies **locally**. It does not call GitHub Actions.
Local .NET policy assertions exercise the allowlist behavior. The optional Python
smoke test checks MCP initialize and tool listing, without requiring Office.

## MCP host configuration

After building, configure your MCP host with an **absolute** local path.
Example configuration for a client supporting the common mcpServers format:

~~~json
{
  "mcpServers": {
    "msmcp": {
      "command": "dotnet",
      "env": {
        "MSMCP_ALLOWED_FILES": "C:\\test\\sample.xlsx"
      },
      "args": [
        "C:\\YOUR\\PATH\\ms_mcp\\src\\MSMCP\\bin\\Release\\net10.0-windows\\MSMCP.dll"
      ]
    }
  }
}
~~~

Different MCP clients have different config formats. Point directly to the
built DLL rather than running dotnet run as a server (build output could
interfere with stdio JSON-RPC).

Start Word, Excel or PowerPoint yourself, open a **test document**, then call:

1. OfficeListApplications()
2. OfficeListDocuments("excel")
3. OfficeReadDocument("excel", 1, "Book1", 5) (replace index and name with actual results).

If Office is running but MSMCP cannot attach, switch focus away from the Office
window and retry; COM's Running Object Table registration is not always immediate.

## Boundaries and known limitations

- Windows **desktop** only; not a background server, macOS backend or cloud API.
- One available COM instance per Office app; concurrent instances may be incomplete.
- COM requests can hang if Office is busy. The server reports a timeout, but
  the underlying STA call may continue. Further requests then remain blocked.
- Tools return content to your MCP host. Only connect trusted hosts and use
  non-confidential documents during initial testing.
- Only exact allowlisted saved local files are listed or read.
- No write methods are exposed. Office itself may still perform background
  activity when properties are accessed.

For security details see [SECURITY.md](SECURITY.md).
For features and acceptance status see [docs/ROADMAP.md](docs/ROADMAP.md).
For reproducible offline verification see [docs/LOCAL_ACCEPTANCE.md](docs/LOCAL_ACCEPTANCE.md).

## Non-negotiable repository rule

**GitHub Actions are prohibited.** No .github/workflows directory, hosted CI jobs
or Actions-backed testing. Validation is performed manually on a local machine.
A repository administrator can additionally disable Actions in repository settings.

## Development status

This is a code-first proof of concept, not a production release.
Before merging the development PR, build locally and test with actual desktop Office.

Not affiliated with Microsoft. License has not yet been selected.
