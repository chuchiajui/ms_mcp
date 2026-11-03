# MSMCP Word 全功能資格考試

**狀態：考試框架已建立；313 項工具尚未完成 Word 實機考試。**

這是 Word MCP v1.0 的發布資格測試，不是展示、MCP 工具清單或一次成功的 dotnet build。每一個 Word MCP 方法都應有獨立正向與反向考題、操作前後證據；跨工具流程與文件完整性另外評分。沒有執行、沒有證據或只通過靜態檢查，一律不得標為通過。

目前基準是 313 個 Word 專用工具、280 項能力矩陣，其中仍有 0 項 not_implemented；另有 6 項為明確縮小範圍的外部／OOXML 後端。若程式碼方法增加／刪除，盤點程式會直接反映實際差異。

## 考試環境

- 有 Microsoft Word 桌面版的 Windows，.NET 10 SDK、Node.js 22+、Python 3、MCP 客戶端。
- 只使用虛構文件或合成資料。每次變更使用乾淨副本，先備份，並把測試文件逐一加入 MSMCP_ALLOWED_FILES。
- 對高風險功能開啟相應的獨立 opt-in 並經本機授權；不得使用真實密碼、私人文件或客戶資料。
- Word COM 實機測試一律於本機進行。只有 main 分支上一個已明確授權的手動 Windows 編譯／協定檢查例外，僅能執行一次，不得新增或重複執行 Actions。

## 產生 313 題與考試素材

在儲存庫根目錄執行：

    npm run test:source
    python scripts/word_exam.py inventory --require-count 313 --output .word-exam/inventory.json
    python scripts/word_exam_fixtures.py --out-dir .word-exam/fixtures
    python scripts/word_exam.py init --require-count 313 --run-dir .word-exam/runs/qualification-001

inventory 會掃描所有 Word MCP 公開方法，生成各工具獨立案例，包含方法名稱、來源、功能矩陣 ID、情境、風險、正反向考題、必備證據。未映射到矩陣的工具也不得漏考。

fixtures 使用 Python 標準函式庫產生 research_report.docx（50 個合成章節，49 個強制分頁）、review_A.docx、review_B.docx、forms.docx、tables.docx、mail_merge.csv（20 筆虛構資料）、chart_data.csv、sample.png、icon.svg 與 SHA-256 manifest。這些是基本 OOXML 測試素材，Word 實際頁數與排版仍要實機驗證。

**特別限制：** 素材生成不包括實際 SmartArt、內嵌圖表工作簿、註解執行緒、追蹤修訂、數位簽章、密碼保護、DOTX Building Blocks。這些必須在 Word 裡另外建立；生成檔案不算工具通過。

## 七道獨立資格關卡

| 關卡 ID | 驗證範圍 | 無 Word 的本機環境能否完成 |
|---|---|---|
| source_audit | 313 個工具與矩陣、原始碼安全一致 | 可以 |
| windows_build | Release 編譯，警告視為錯誤 | 可以 |
| mcp_protocol | initialize、tools/list、tools/call 協定 | 可以 |
| policy_security | 白名單、拒絕寫入、取消授權、資料變更 | 部分 |
| ooxml_integrity | ZIP／關聯、文本、欄位與格式完整性 | 部分 |
| word_desktop | Word 實際畫面、圖表、修訂、公式 | 不可以 |
| cross_tool_scenarios | 跨工具一致性、誤操作與失敗恢復 | 不可以 |

## 每個工具的考題

每個 WT-Word... 案例有 4 種證據：positive（真實 MCP 操作及正確結果）、negative（錯誤與拒絕的證明）、before（前狀態或檔案）、after（後狀態或檔案）。所有證據檔案須放入同一個考試 run 目錄。每次 pass 必須有至少 90 分、證據、實際驗收者和具體觀察，否則工具會拒絕登記。

範例：真的完成 WordReadTableCell 測試後，先建立 4 份證據檔案，再執行：

    python scripts/word_exam.py record --run-dir .word-exam/runs/qualification-001 --method WordReadTableCell --status pass --score 96 --severity none --witness examiner-01 --positive evidence/positive.json --negative evidence/negative.json --before evidence/before.txt --after evidence/after.txt --notes "Word table text matched; invalid cell was refused."

登記獨立關卡（只有完成實際測試並有紀錄才可 pass）：

    python scripts/word_exam.py gate --run-dir .word-exam/runs/qualification-001 --name mcp_protocol --status pass --evidence evidence/protocol-log.txt --witness examiner-01

取得成績：

    python scripts/word_exam.py report --run-dir .word-exam/runs/qualification-001
    python scripts/word_exam.py report --run-dir .word-exam/runs/qualification-001 --require-qualified

上述是操作範例，不代表 WordReadTableCell 已經通過；init 時全部成績均是 not_run。

## 跨工具實作考試

R1 研究報告：長篇研究文件、章節標題、目錄、註腳、文獻、書籤、交叉引用、公式、表格、圖表，驗證輸出 PDF 與 DOCX。

R2 企業報告：多層編號、圖片與替代文字、浮水印、SmartArt、頁首頁尾、跨節排版及圖表資料工作簿，須在 Word 比對畫面。

R3 協作審閱：A/B 兩版比較與合併、註解／回覆、追蹤修訂、接受與拒絕修訂，原始文件不能意外被覆寫。

R4 行政表單：傳統表單、現代內容控制項、下拉／日期／核取、Custom XML、Building Blocks、鎖定與範本更新，確認拒絕過期快照。

R5 批次公文：只用合成 CSV，合併成新的未儲存 Word 文件，嚴禁擅自寄信、列印、覆寫檔案或讀取未授權來源。

R6 保護與檔案生命週期：本機遮蔽密碼、文件保護、最終版、Undo／Redo、匯出、檔案開關及失敗後狀態，密碼不可經由 MCP 傳送。

R7 逆境與安全：對每項寫入工具測試錯誤索引、錯誤白名單、取消授權、已變更文件、唯讀／保護情況與部分失敗，確保不誤報成功或擅改文件。

跨工具任務 **不能代替** 全部 313 個獨立方法測試；未在七種任務出現的工具還要設個別實機題目。

## 評分與發布門檻

每工具 100 分：功能結果 40、格式與資料完整性 20、安全性 20、故障處理 10、重複執行穩定度 10。90 分以上且沒有重大／嚴重安全問題才能 PASS。

正式 QUALIFIED 必須同時滿足：全部 313 個工具真實 PASS；全部七道關卡真實 PASS；沒有 major/critical 事故；能力矩陣不再有 not_implemented。若決定縮小 v1.0 宣稱範圍，須另外發布經版本控管的範圍契約，不得降低本「全功能」考試標準。

考試結果為驗收人員附證據的紀錄，不能把它冒充為自動化 Word COM 證明。**目前本框架記錄的實機通過工具數為零。**

## 額度與隱私

考試程式不呼叫 GitHub Actions，也不建立定時任務；僅有 main 上單次人工授權的編譯驗證例外，其餘均禁止。不要把考試證據、私人路徑、密碼、權杖或實際文件推送到公開儲存庫；建議放在 gitignored 的 .word-exam 目錄。
