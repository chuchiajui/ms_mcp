# MSMCP Word — provider contracts and remaining native-parity limitations

**Status:** PR #4 is source-only Draft. All **280 rows of the curated engineering matrix** now map to source methods, but some rows explicitly cover **narrower behavior** than a full Microsoft Word feature. The code defines **313 Word MCP methods** plus **7 baseline Office methods**. **None of the new methods has been certified by interactive Word acceptance.** The catalog is not every native Ribbon command.

## Implemented source backends, explicitly scoped

| Catalog capability | Actual callable method(s) | Exact behavior | Not claimed |
| --- | --- | --- | --- |
| Recover AutoRecover | `WordPreserveAutoRecoverCandidate`, `WordOpenApprovedRecoveryCandidate` | Preserve an exact, explicitly allowlisted ASD/WBK/DOCX candidate with SHA-256; optionally ask an already-running Word instance to open it **read-only** | Not automatic recovery discovery, damaged-file repair or guaranteed retrieval of unsaved changes |
| Compress pictures | `WordOptimizeEmbeddedJpegsToNewDocx` | JPEG quality 45–90; create a new, no-overwrite DOCX; retain XML and non-JPEG media; reject package signatures; compare source hashes | Not PNG/HEIC resizing, lossless compression, Word's native compression preset or guaranteed unchanged rendering |
| Grammar suggestions | `WordLocalGrammarSuggestions` | Connect to self-hosted LanguageTool on fixed loopback `127.0.0.1:8081`; return offsets and alternative phrases | Not Microsoft Editor's proprietary suggestions, not a cloud fallback, not automatic document edits |
| Accessibility audit | `WordAuditSavedDocxAccessibility` | Analyze saved OOXML for missing image alt text, skipped heading levels, empty links, table-header markers and title | Not the complete proprietary Word checker, layout/contrast/screen reader certification or unsaved content |
| Translation | `WordAzureTranslateRange` | After independent opt-in and native Yes/No confirmation, transmit **only an exactly verified selected range** to Azure Translator v3; return preview, never modify Word | Not offline translation, free/unmetered Azure service, silent disclosure or automatic replacement |
| Screen-reader landmarks | `WordListSavedDocxLandmarks` | Return saved OOXML heading, table, header and footer structural landmarks | Not actual NVDA/Narrator verification or HTML/ARIA landmarks |

## Required opt-ins and dependencies

Normal safety still requires **MSMCP_ALLOWED_FILES** with explicit document/candidate paths; no directory-wide wildcard.

- **Recovery candidate (ASD/WBK):** `MSMCP_ENABLE_WRITES=1`, `MSMCP_ENABLE_FILE_IO=1`, `MSMCP_ENABLE_RECOVERY_IO=1`, exact path in `MSMCP_ALLOWED_RECOVERY_FILES` and `MSMCP_ALLOWED_FILES`; a new output must additionally be in `MSMCP_ALLOWED_NEW_FILES`. Preserved file retains its original extension. Native user confirmation required for open or copy.
- **Image optimization:** `MSMCP_ENABLE_WRITES=1`, `MSMCP_ENABLE_FILE_IO=1`, `MSMCP_ENABLE_IMAGE_REENCODE=1`; source in `MSMCP_ALLOWED_FILES` and target **separately in both** `MSMCP_ALLOWED_FILES` and `MSMCP_ALLOWED_NEW_FILES`. Original must be saved, local and at most 50 MB. The output must not already exist. This is deliberately lossy JPEG-only compression.
- **Local grammar:** run a trusted self-hosted LanguageTool server listening on **127.0.0.1:8081**, set `MSMCP_ENABLE_LOCAL_GRAMMAR=1`. The tool rejects proxies and redirects; does not invoke the public LanguageTool API. A configured local server is required for useful results.
- **Translation:** set `MSMCP_ENABLE_TRANSLATION_NETWORK=1` and `MSMCP_AZURE_TRANSLATOR_KEY` to a valid local secret; optionally `MSMCP_AZURE_TRANSLATOR_REGION`. Endpoint is fixed to `https://api.cognitive.microsofttranslator.com` over HTTPS. The selected text and language codes may leave the computer and incur Azure charges. No keys go in repositories or MCP method arguments.
- **Structural accessibility:** read-only on the **saved DOCX** from an explicitly allowlisted, already-open document. Unsaved changes are intentionally refused. No external network.
- **MathML:** `MSMCP_ENABLE_CLIPBOARD_IO=1` permits a bounded, explicitly consented native equation paste. Clipboard restore can fail; this must be examined during Word testing.
- **Digital signing:** `MSMCP_ENABLE_SIGNATURE_IO=1` plus file I/O and writes. Never use personal production certificates in early tests.

## Source != Windows build != live Word acceptance

`npm run test:source` checks static contracts. `npm test` on Windows checks .NET Release build, policy tests and MCP handshake. Neither proves Office COM, JPEG rendering, recovery correctness, signed file trust, external API credentials, installed local LanguageTool, actual accessibility checker findings or screen reader behavior.

The **313-method examination** in `docs/WORD_FULL_EXAM.md` remains fail-closed and needs positive/negative/before/after evidence per method and all seven release gates. Until then keep PR #4 Draft. The v1.0 claim must not be **full native Word parity** merely because the scoped 280-row matrix is filled.

## References

- Word object model: https://learn.microsoft.com/en-us/office/vba/api/overview/word/object-model
- Word Documents.Open: https://learn.microsoft.com/en-us/office/vba/api/word.documents.open
- Azure Translator v3: https://learn.microsoft.com/en-us/rest/api/translator/translator/translate?view=rest-translator-v3.0
- LanguageTool local HTTP service: https://dev.languagetool.org/http-server.html
- Word accessibility checker: https://support.microsoft.com/en-us/accessibility/office-accessibility/improve-accessibility-with-the-accessibility-checker
- Open XML: https://learn.microsoft.com/en-us/office/open-xml/word/overview
