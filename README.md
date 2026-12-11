# SRAM Wafer Measurement v2.8.12

從 SRAM ASC 依完整 TNO 匯入 CURRENT、FCNTD、VMIN。每次執行只產生一份 Excel 報表，所有選取的 LOT 與 wafer 資料集中在同一份活頁簿。

## 下載

- [暫時列印用和解書範本 PDF（免密碼）](https://github.com/LienHC/sram-wafer-measurement/raw/refs/heads/temp-print-20261211055403/print-template.pdf)
- [Excel VBA 工具](https://github.com/LienHC/sram-wafer-measurement/raw/refs/tags/v2.8.12/SRAM_Wafer_Measurement_v2.8.12.xlsm)
- [多 LOT 範例報表](https://github.com/LienHC/sram-wafer-measurement/raw/refs/tags/v2.8.10/demo/Combined_LOT_Report_v2.8.10.xlsx)
- [完整套件](https://github.com/LienHC/sram-wafer-measurement/archive/refs/tags/v2.8.12.zip)
- [VBA 主模組](Measurement.bas) · [磁碟暫存類別](RecordStore.cls) · [測試結果](Report-version-test-results.txt) · [版本紀錄](CHANGELOG.md)

## 設定與操作

1. 使用桌面 Excel 開啟工具並依公司政策啟用 VBA。
2. Config 第五列起，A 欄填 TNO，B 欄選填電流輸出單位 mA 或 uA，留白預設 uA。C 欄 Item name 為選填說明，欄寬 120。
3. D 欄 Map borders 下方 D5:D29 預設留白。可填 #01～#25 作為 wafer 排序優先順序，由上到下讀取。這份清單獨立於 A:C 的 TNO 設定。
4. 按 Import and Analyze，多選 ASC。只開啟一次選檔視窗。結果存到第一份 ASC 所在目錄下的新報表資料夾，完成後自動開啟唯一的一份報表。
5. Sort Maps 可按 TNO 數字與 WT 數字升冪整理已開啟報表的地圖分頁。
6. 輸出後先開啟 Index，點 TNO 或 Open List 查看資料、Open Map 查看地圖、Open Plot 跳至箱形圖。List 預設不產生 Box Plot；選擇 List 後按 Generate / Refresh Box Plots 才生成或更新，並保持工具 .xlsm 開啟。

## 地圖與分頁

地圖只排列當前 TNO、WT、量測有資料的 wafer，沒有資料的片號會略過，排列中不保留缺片位置。手動填入的片號優先，其餘有效片號按升冪接續。每排最多五片，圖與圖之間無空白儲存格。依已匯入晶粒與 CATLST 座標保留 wafer 外形框線，該測項缺值仍保留空白格。

單一 LOT 使用 #01、T110 WT1 等分頁名稱。多 LOT 使用 L01_、L02_ 等前綴，原始含子批 LOT ID 可從各 LOT 的 Import Info 核對。同片號跨 LOT 會保留為不同分頁與地圖。

wafer 明細使用兩列標頭：A1:C1 合併顯示 LOT6#Wafer_WT，例如 FAX841#10_WT1；多 WT 顯示為 FAX841#10_WT1_WT2_WT3。第 2 列為 X/Y/CAT 與數字 TNO 篩選列，第 3 列起為資料。TNO 註解保留 WT、型態、電流單位與 item name，不另佔單位列。X/Y 欄寬 8、CAT 欄寬 9，篩選列高 24，減少箭頭遮字；凍結前兩列及 X/Y/CAT 欄。Map 凍結標題列。Import Info、Import Index、Records、Import Warnings 等記錄頁排在最後。

## 量測與來源核對

- 精確比對完整 TNO。設定 110 可讀取 TNO=110，略過 TNO=1100。
- CURRENT 接受 ASC 來源 A、mA、uA，依 Config 換算成 mA 或 uA。ASC 的 FCNTD 為 Fail Bit Count，解析後輸出名稱使用 FBC。
- VMIN 接受 V、mV、uV，統一輸出 V。例如 0.58 V、580 mV 與 580000 uV 都輸出 0.58。未標單位的數值依既有規則視為 V。99.99 顯示淺藍底 Pass，-99.99 顯示灰底 -。
- 三種量測遇到 ****、####、---- 等符號值時輸出 -，繼續處理後續資料。Records 保留 ASC 原文、來源檔、行號及量測型態。
- 缺少指定 TNO 時略過並記錄在 Import Warnings。資料矛盾或檔頭錯誤時會提示來源，驗證失敗不留下半份報表。
- CAT 取自 TNO=1000 的 CATLST，按第一個 1 的位置判定，依各 WT 保留。
- 左下狀態列顯示階段進度與耗時，完成訊息列出總耗時。

## 檔名

LOT 顯示與輸出檔名均使用前六碼。單一 LOT 例如 FAX841_WT1-WT3_2pcs_TNOdata_20261204_v001.xlsx。多 LOT 例如 FAX841_WT1-WT2_2lots_3pcs_TNOdata_20261204_v001.xlsx，前綴取第一份來源檔的 LOT 前六碼，片數為所有 LOT 的有效 wafer 總數。完整 LOT ID 保存在報表內供核對。同一輸出目錄內，同一基礎檔名（含日期）第一次使用 `_v001`，之後取現存最高版號加一。若 Excel 已開啟同名檔案，會略過該版號。輸出資料夾使用相同版號。

## 驗證

以 [模擬 ASC](examples/) 在桌面 Excel 驗證每次只輸出一份、跨 LOT 同片號隔離、預設空白及手動排序、缺片緊密排列、凍結、特殊值與缺項處理。實機 ASC 欄位仍需與設備樣本核對。

LOT 分組固定取前六碼，子批後綴不參與分組。相同六碼與片號的相同 STEP 合併到同一 WT，依不同 STEP 數字升冪決定 WT。相同座標及測項的相同數值合併顯示，原始記錄完整保留；數值衝突時提示來源。

發生錯誤時，視窗顯示原始數字／十六進位錯誤碼、程序及 VBA 行號、處理階段、ASC 檔名、來源行號、TNO 與原始內容。工具的 Error Log 保留紀錄，另在使用者 TEMP 的 SRAM_Wafer_Measurement_Error.log 追加文字記錄。請提供完整錯誤視窗或對應紀錄供定位。


## 大量 Records 寫入

Records 以每批 2,000 列寫入，每批釋放暫存陣列，原始資料欄使用固定欄寬。超過 Excel 單格 32,767 字元的 ASC 原文，第一段放在 Records，後續各段保留在 Raw Continuation；依 Records row 與 Part 順序串接可還原完整原文。

寫入失敗時的診斷會顯示 writeRows 的 VBA 行號、正在寫入的輸出列範圍與該批次的來源記錄。來源資訊代表準備寫入的批次內容，可配合 Records 列範圍核對。

[大量測試結果](Large-test-results.txt) 驗證 77,494 列 × 10 欄、跨 2,000 列批次邊界，以及超過 70,000 字元的原文重建。可執行 check_large.ps1 重跑。實際設備 ASC 的原始錯誤原因仍需以新版重跑的結果確認。


Records 超過單張工作表的列數上限時，會自動建立 Records 2、Records 3 等接續分頁，各頁保留欄頭。分頁仍在同一份報表內，記錄頁排在最後。Raw Continuation 增加 Records sheet 欄，與 Records row 一起指出原文對應位置。範圍檢查前會先更新目前的表名、總列數與工作表上限。

[百萬筆分頁測試](Pagination-test-results.txt) 可由 check_pagination.ps1 重跑，測試超過實際 Excel 1,048,576 列的分頁邊界。

多 LOT 分頁合併、來源連結與凍結測試見 [分頁整合測試](Pagination-integration-results.txt)。整合測試只在測試記憶體中縮小列數上限，正式工具使用 Excel 實際上限。


## 大型 ASC 與記憶體

原始解析紀錄及 Records 明細改用使用者 TEMP 目錄中的 Unicode 暫存檔逐筆處理。ASC 每次讀取 65,536 個字元，Records 每批寫入 2,000 列；wafer 明細與 Map 依最多約 20,000 個陣列元素分批寫入。單一 LOT 直接使用建立好的活頁簿，避免額外複製整份報表。

成功及錯誤清理均會關閉並刪除這些暫存檔。暫存欄位保留數字、空白、Unicode、控制字元及超長原文，分頁及 Raw Continuation 仍適用。執行時需要 TEMP 磁碟空間。

[記憶體比較結果](Memory-test-results.txt) 使用同一份約 79 MB ASC，與 v2.0.4 比較獨立 Excel 程序的峰值。[串流驗證](Streaming-test-results.txt) 包含跨批次晶粒與 Map、文字及數值完整性、正常及錯誤清理。[百萬筆驗證](Pagination-test-results.txt) 確認分頁能力。

磁碟暫存會增加讀寫耗時。Excel 已建立的儲存格、格式、唯一晶粒及量測索引仍占記憶體；單筆極長 ASC 記錄仍須在記憶體中解析。此設計降低峰值，容量仍受 Excel 位元數、可用記憶體與磁碟空間影響。目前實測環境為 64 位元 Excel。


本機 64 位元 Excel 的同一份 79,421,900 bytes 測試檔包含 77,493 筆量測。v2.0.4 峰值工作集 781.3 MiB、執行 30.1 秒；v2.1.0 峰值工作集 261.5 MiB、執行 50.0 秒，峰值降低 66.5%。這是本次測試結果，其他資料結構及電腦的容量與時間會不同。


## 緊湊 Map 版面

Map 標題保留在第 1 列，wafer 標題直接從第 2 列開始，第 3 列顯示座標。標題列高 30，座標欄寬設定 2.75、Chip 欄寬設定 3.63，座標列高 15、資料列高 16。第一列標題字級 20、wafer 片號標題字級 26、X/Y 座標字級 11、Chip 數值字級 10，Map 全部文字與按鈕加粗。Map 分頁固定 100% 檢視比例，並凍結總標題列。

同一 wafer 已讀取的晶粒位置，即使該 TNO 沒有數值，也保留框線。CATLST 中的有效晶粒座標亦納入輪廓；外圍未出現的座標留白。測試見 [Map 版面驗證](Map-layout-test-results.txt)。

![Excel Wafer Map preview](Map-layout-preview.png)

By wafer 分頁的 X、Y 與各 WT CAT 欄寬縮為 6，量測欄維持 14，座標與 CAT 仍置中顯示並保留凍結窗格。


## 每張 Map 的八色量化表

Map 下方提供 Color1～Color8、From、To 與 Apply Colors。首次匯入依該 Map 所有 wafer 的有效數值自動產生區間，並套用預設顏色。座標、空白、Pass 與 - 都不參與區間計算，實測 0 會保留。

- 新報表的 FCNTD 使用整數界限，下一階 From 直接參照上一階 To。共用界限歸下一階，最後一階包含 To，避免相同數值重複歸類。舊版未連動報表保留原有含上下限的規則。
- Color Range 的儲存格使用 ROUND 公式產生預設界限，下一階 From 直接參照上一階 To（例如 =F15）。修改某階 To=5，下一階 From 立即成為 5，後續 To 依原步距繼續計算。單值資料也會產生有效遞增區間，最後一階預設涵蓋原始最大值。
- 可修改 From、To，再按 Apply Colors。Color1～Color8 標籤的儲存格底色也可自行更換，按鈕會採用這些顏色。
- 空白晶粒保留外形框線。VMIN 的 Pass 與 - 使用原本的固定底色。只有 Pass 或 - 的 Map，區間預設留白。
- 表格下方顯示有效數值筆數與未涵蓋的筆數。重疊、順序錯誤或非數字的區間會提示錯誤，保留上一次成功套用的色彩。

每張 Map 的設定獨立。Apply Colors 呼叫匯入工具中的 VBA，操作時請保持工具 .xlsm 開啟，並依公司政策啟用巨集。工具改名後，可按 Config 的 Sort Maps 重新連結已開啟報表的上色按鈕。下載範例報表的按鈕連結到同版工具的下載檔名。

[上色驗證結果](Map-color-test-results.txt) 包含邊界、特殊值、個別分頁、儲存重開、多 LOT 及工具改名連結。

![Eight editable map color bands](Map-color-preview.png)

Wafer 標題使用 RGB(252,213,180)，X/Y 軸使用 RGB(217,217,217)。八階配色由低至高為 RGB(51,102,255)、(0,204,255)、(0,255,255)、(204,255,255)、(255,255,153)、(255,204,0)、(255,153,0)、(255,102,0)，最低階使用白字。依提供的八個 RGB 採用八階。

Map 依原始數值顯示：≥100 不顯示小數，1≤數值<100 顯示一位小數，<1 保留數據所需小數位（0.81、0.765）；0 顯示 0，極小非零值可用科學記號。Color Range 使用一般數值格式以供編輯公式。資料、座標、片號標題及區間欄保留自動縮字容錯，儲存值與上色比較保持原精度。

## TNO List 整合

每次匯入自動新增 List T110 等分頁，依 Config 的 TNO 順序建立。同 LOT／TNO 的各 WT 與量測型態在同頁分區顯示，每區使用 X、Y、#01、#02… 欄位，以同一座標將各 wafer 數值並排；僅納入該區有資料的片號，依片號升冪排列。缺少某片的座標記錄保持空白，0、Pass 與 - 保留。CAT 仍保存在原 wafer 明細。

每區標題標示 LOT、TNO、WT、型態、單位及 item name，第二列為 X/Y 與 wafer 欄位；下一區緊接在上一區資料之後。List 凍結首兩列及 X/Y 兩欄。使用既有值索引與有界陣列批次寫入，超過 Excel 列數時續頁並重複該區標題與欄位，避免跨頁遺漏。多 LOT 沿用前六碼分組與 L01_/L02_ 分頁前綴。

[List 核對結果](List-test-results.txt)

![Per-TNO wafer list](List-preview.png)

## 運行時間最佳化 v2.5.1

維持現有 Config、Wafer、List、Map 與記錄頁架構。預先整理每片 wafer 的連續座標範圍，同 LOT 各 Map 重用範圍索引，再分批設定框線；缺少欄位名稱的原文先略過對應正規表示式搜尋，既有解析與驗證規則保留。

在本機 64-bit Excel、21,600 筆模擬 ASC、3 wafer／2 WT／6 TNO 下，各執行兩次，平均總耗時 20.123 → 12.755 秒，縮短約 36.6%；Map 階段 6.949 → 1.283 秒，縮短約 81.5%。實際速度隨資料與環境而異。

逐格比對新舊報表的 24 分頁、336,874 個已儲存儲存格，數值、格式、框線、配色、註解、合併、篩選、顯示設定及條件格式相符。另以 260 個不連續區段驗證跨批次框線及空洞，並通過原有匯入、List、Map、特殊值與串流批次測試。

[效能測試說明](PERFORMANCE.md) · [新舊輸出核對](Performance-equivalence.txt)

## Map 顯示 v2.5.2

Map 與量化表最多顯示小數點後兩位，CURRENT/VMIN 固定兩位，FCNTD 保留整數。所有 Map 分頁儲存為 70% 檢視比例。Wafer、List 與 Records 的數值精度及輸出格式沿用既有規則。

## Map 格線與間距 v2.5.3

套用上述列高、欄寬與字級作為所有 Map 的共同基準，各 wafer 仍緊鄰排列、每排最多五片。Wafer Chip 有效外形內的格線使用虛線，空白晶粒仍保留虛線外形；標題、座標與量化表使用實線，與座標共用的邊界為實線。形狀外的空洞不額外補上整張矩形格線。

維持 70% 檢視比例、兩位小數與自動縮字。Excel 會按字型與像素對欄寬取整，讀回值可能與設定值略有差異。其餘 Wafer、List 與記錄頁沿用原有版面。

## ShrinkToFit 1004 容錯 v2.5.4

對應 v2.5.3 的 report／VBA 7510 行錯誤：Excel 拒絕對 Map 座標列套用 ShrinkToFit。所有自動縮字設定改由獨立容錯程序處理；若失敗，保留既有字級繼續完成有效報表。混合合併儲存格不整區套用此屬性，避免 Excel 將獨立區段重新合併。

容錯僅限自動縮字顯示設定，資料驗證、寫入與儲存錯誤仍使用原有診斷與失敗清理。Map 字級、框線、70% 縮放及數值精度維持原規格。

[故障注入結果](Display-fallback-test-results.txt)：讓每次 ShrinkToFit 都拋出 Excel 1004，仍能輸出完整 24 筆模擬來源記錄，Wafer、List、Map 及特殊值均正常。測試環境為 64-bit Excel；使用者回報來自 32-bit Excel，尚未完成該環境實機驗證。此錯誤本身不足以判定記憶體耗盡。

## 輸出配置 v2.6.0

- 分頁類別順序固定為 #Wafer → Map → List → 記錄頁，Sort Maps 也會恢復此順序。
- v2.6.0 曾使用 A1:C1 LOT／Wafer、A2:C2 WT 與第四列篩選；v2.8.1 已改為上述兩列精簡標頭，資料從第三列開始。
- 所有 Map 改為 100% 檢視比例，沿用 30／15 列高、2.75／3.63 欄寬、26／11／10 字級及虛線／實線規格。
- Color Range 改用 Round 動態產生可見界限，保留原始數值與上色精度；FCNTD 維持含上下限的整數區間。
- 進度比例不倒退。Excel 將狀態列重設為 Boolean False 或文字 FALSE 時，會補回進度文字，避免 50% 階段顯示 False；完成／失敗後仍恢復原狀態設定。

[List 與進度驗證](List-test-results.txt) 包含各 wafer 數值核對、跨 WT／型態分區、缺失資料、模擬列數上限續頁、篩選、分頁順序與 FALSE 狀態恢復。測試使用本機 64-bit Excel 與模擬 ASC；32-bit 實機尚未驗證，既有 ShrinkToFit 容錯繼續保留。

## 公式連動與數值顯示 v2.6.1

Color Range 的 ROUND 位於儲存格公式中。第一階 From 是起點，之後各階 From 參照前一階 To；To 使用 ROUND(本階 From + 預設步距, 位數)，一般使用 15 位，極小步距增加 ROUND 位數以避免界限歸零；最後一階初始值涵蓋原始最大值。可直接輸入 To 覆蓋該儲存格公式，下一階 From 仍會立即連動。修改完成後按 Apply Colors，才會驗證並更新上色；尚未套用時保留上一次有效色彩。

新的所有量測 Map 共用 [From, To) 規則，最末階包含 To。例如 Color1 To=5、Color2 From=5，原始值 5 歸 Color2。修改造成反向、重疊或 FCNTD 非整數界限時，原有驗證會保留上一次成功上色結果。既有舊報表的未連動整數區間仍可使用。

| 原始數值 | Map 顯示 |
|---:|---:|
| 100.49 | 100 |
| 99.94 | 99.9 |
| 1.04 | 1.0 |
| 0.81 | 0.81 |
| 0.765 | 0.765 |
| 0 | 0 |

此規則僅修改 Map 顯示，Wafer、List、Records 與原始數值均保留。100% 比例、既有版面、分頁排序及 ShrinkToFit 容錯維持。新舊上色、即時公式、存檔重開與各數值門檻已透過 [Excel 測試](Map-color-test-results.txt) 核對。

## Map 外框 v2.6.2

每片 Wafer Map 的最外圍新增完整四邊深灰色實線框（RGB 89,89,89，Medium），範圍包含片號標題、座標與 Chip 矩陣。空白角落也保留外框；矩陣內部的 Chip 虛線、空白外形與不連續空洞沿用原規格。只對有資料的 wafer 加框，不新增空白 Map 或間隔。

保留 Color Range 公式連動、依數值顯示小數、100% 比例及分頁排序。已驗證相鄰多片 Map 的四邊外框與 260 個不連續區段的內部格線。[Map 驗證結果](Map-layout-test-results.txt)

## Index、List Box Plot 與多 LOT v2.8.0

輸出第一頁為 Index，依 Config 的 TNO 順序列出各 LOT、WT、型態、單位及說明。數字 TNO 可直接跳至 List 對應區塊，另有 Map 與 Box Plot 連結。未出現的 TNO 標示 Skipped: no data。工具仍保留 Config，輸出報表以 Index 取代 Config；其後順序為 wafer、Map、List、記錄頁。

不同 LOT 前六碼即使片號相同仍分開處理；相同前六碼的子批合併。每個 LOT6＋wafer 依不同 STEP 數字升冪決定 WT1～WT3，不以選檔順序判定。[多 LOT／WT 驗證](MultiLOT-WT-test-results.txt) 涵蓋兩個 LOT 同片號、三個 WT、子批與缺少 TNO，以及所有快速連結。

Map borders D5:D29 僅設定 wafer 優先順序，不需填 LOT ID。LOT 由 ASC 檔頭讀取；留白自動按片號升冪。進度保持遞增，Excel 重設為 Boolean False 或文字 FALSE 時重建階段文字，完成與失敗皆恢復狀態列。

![Index](Index-preview.png)

### 自動 List 箱形圖

每個 LOT／TNO／WT／型態可在 List 按 Generate / Refresh Box Plots 建立箱形圖，合併所有續頁的有效數值。預設輸出不建立任何圖表或統計分頁。Map 僅保留 Apply Colors 與返回 Index。按鈕根據當前 List 生成／更新圖表及 Index 連結；若已無數值則清除舊圖及連結。資料超過 5,000 列時，圖表放在資料右側，避免貼近 Excel 列數上限。

- 座標軸使用 Current(uA)、Current(mA)、Fail Bit Count(ea)、Vmin(V)。
- 藍框為 Q1～Q3，橘線為 Median，並顯示原始單位的中位數數值；Wafer 之間加入垂直格線。
- 四分位採 inclusive 插值；鬚線為 Tukey 1.5 IQR 範圍內最外側實際值。空白、Pass、-、錯誤及文字不參與統計，0 與負值保留。
- 每片所有有效數值參與精確統計；離群點最多繪出 2,000 點，按排序位置等距抽樣，實際繪出／總離群數保留在 Box Plot Data。
- Box Plot Data 隱藏頁保留來源 List／WT／型態、各片 N、Min、Q1、Median、Q3、Max、Whisker、IQR、Fence 與離群數；S:T 保留顯示比例及門檻。原始統計不因對數顯示改變。

當最大絕對值與最小非零絕對值的比值至少 100，自動使用對數顯示。全部正值使用 Log10；包含 0 或負值時使用 Signed log10，保留其方向與零點。以最小非零絕對值 t 作門檻，|v|≤t 時顯示位置為 v/t，其餘為 sign(v)×(1+log10(|v|/t))。Y 軸刻度與中位數標籤仍顯示原始單位；顯示比例 Log10／Signed log10 保留在 Box Plot Data。全零、單一值與較小差距使用線性比例。

圖表儲存在結果 XLSX，關閉工具仍可查看；刷新與上色需開啟 XLSM。工具更名後可用 Sort Maps 重新連結按鈕。範例報表包含 Index 與生成圖表按鈕，預設未生成圖表。

舊版圖表範例：[Box Plot 預覽](Box-plot-preview.png)；本版標題改為僅顯示 item name。

### 錯誤防護與驗證

v2.6.2 第 7110 行位於 wafer WT 標頭寫入。模擬多 LOT／WT 在原版未重現該 1004；新版先解除標頭區合併、以陣列批次寫入，遇 1004 縮小批次重試，持續失敗則保留原錯誤碼、LOT、片號、儲存格範圍、來源 ASC 與 VBA 行號，且不發布半份報表。[原版基準](MultiLOT-WT-baseline.txt) · [標頭故障注入驗證](Header-fallback-test-results.txt)。

使用標準 XY 圖表系列，不使用 xlBoxwhisker、AddChart2 或新版動態陣列公式。原始記錄採磁碟暫存及有界批次，箱形圖一次僅排序一片 wafer 的 Double 陣列。本機 Office 16.0／64-bit Excel 已驗證；尚無獨立 Excel 2016／32-bit 安裝可實測，實際設備錯誤仍需以新版診斷核對。

本版測試涵蓋三種單位軸、已知四分位／中位數／鬚線、正值對數、含零負值對數、全零／單值／無值、List 修改刷新、跨頁統計、存檔重開、缺項、FALSE 狀態恢復與顯示屬性容錯。

[Box Plot 測試](Box-plot-test-results.txt) · [List／進度測試](List-test-results.txt) · [串流測試](Streaming-test-results.txt) · [完整驗證](Test-results.txt)

## 精簡 wafer 標頭 v2.8.1

整合原 A1:C2 的 LOT／wafer／WT 為單列合併標題 A1:C1，取消獨立 WT 與電流單位列。各數字 TNO 可由儲存格註解核對 WT、量測型態、uA/mA 與說明。篩選移至第 2 列，資料自第 3 列開始，凍結窗格同步調整。Map、List 與 Box Plot 的資料與版面維持既有流程。

原始碼套件中的執行檔採版本檔名 SRAM_Wafer_Measurement_v2.8.12.xlsm；先前版本仍可從 Releases 下載。

## 按需 Box Plot 與導覽 v2.8.2

- 預設匯入不建立 Box Plot。選取 List 後按 **Generate / Refresh Box Plots**，只為該 TNO 生成／更新各 WT 的圖表；Index 隨後加入 Open Plot 連結。
- 圖表標題僅顯示 Config 的 item name；留白時以 TNO Number 作備用標題。X 軸不輸出座標軸標題，保留 wafer 刻號。Y 軸固定於最左界，刻度標籤靠左；中位數數值、單位與自動對數顯示仍保留。
- 輸出型態名稱統一為 **FBC**，ASC 原始欄位仍讀取 **FCNTD**。原始文字保留供核對。
- Index 完成後依全部資料欄自動調整欄寬。wafer、Map、List 與可見記錄頁新增 **Back to Index** 按鈕。

本版僅執行與修改直接相關的集中驗證：[結果](On-demand-test-results.txt) · [腳本](check_on_demand.ps1)。舊版測試與預覽保留為歷史紀錄，不代表本版預設自動產圖。Excel 2016／32-bit 的實機驗證限制同前。

## FBC 整數顯示 v2.8.3

ASC 的 FCNTD（輸出型態 FBC）在 Map 與 List 固定使用整數格式 0，不顯示小數點；重新 Apply Colors 後仍維持整數。只改顯示格式，原始數值、其他型態及按需 Box Plot 流程維持不變。[本次必要驗證](FBC-integer-test-results.txt)。

## 圖表起點與 Map 導覽 v2.8.4

Box Plot 的 Y 軸最小值固定為 0（線性與對數顯示均適用）；負值仍保留在原始資料與統計中，但位於顯示範圍之外。圖表左緣位於凍結的 X/Y 欄右側並額外留 12 點間距。Map 新增 Go to List 按鈕，依 Import Index 跳至同 LOT／TNO／WT／型態的 List 區塊。既有 Back to Index、按需生成與 FBC 整數格式保留。[本次必要驗證](Plot-navigation-test-results.txt)。

## Map Y 軸升冪 v2.8.5

所有 Wafer Map 的 Y 座標由上到下依數字由小到大排列，含負座標。分批寫入、晶粒數值與空白 wafer 外形格線使用同一升冪座標換算；X 軸、Map 片號順序、List 與來源數值維持不變。[本次必要驗證](Map-Y-order-test-results.txt)。

## CURRENT 過量程 Fail v2.8.6

CURRENT 的連續星號（例如 ****、**** UA）視為過量程 Fail，wafer、List 與 Map 顯示為 -，Map 使用紅底白字，Apply Colors 後仍維持此標示。其他型態或其他 unavailable 符號沿用原規則。

內部使用明確的非數值標記 CURRENT_OVER_RANGE 保留 Fail 身分，透過條件格式顯示 -，避免與一般缺值混淆；ASC 原文仍保留。這不是電流數值，也不會用任意的大數替代。

Box Plot 分開呈現兩種離群資料：

- 原有數值離群點：橘色圓點，維持原 Tukey 1.5 IQR 判斷。
- 過量程 Fail：獨立紅色三角形，各 wafer 標示 Fail xN (over-range)。標記放在圖表上緣的示意位置，**不代表實際電流值**，也不參與軸範圍、四分位或中位數計算。

統計頁 N 包含有效數值與過量程 Fail；Outliers 為數值離群數加過量程 Fail 數。U:W 分列 Numeric N、Over-range Fail N、Finite outliers，避免混用。Shown outliers 欄仍記錄實際繪出的數值離群點數，紅色 Fail 標記另以計數標示。全為 Fail 的 wafer 仍保留樣本數與紅色標記，數值統計留白。普通缺值不列入樣本數。

例如 6 筆數值＋2 筆 ****：N=8、Numeric N=6、Over-range Fail N=2；中位數與四分位只由 6 筆已知數值計算。這項處理保留總樣本數，但不能推定超量程資料的實際值或完整分布。

[本次必要驗證](Current-overrange-test-results.txt) · [驗證腳本](check_current_overrange.ps1) · [紅色 Fail 與數值離群點範例](demo/Current_Overrange_Report.xlsx)

## 跨 LOT／WT 的工作表容量防護 v2.8.7

v2.8.6 的 writeWaferHeaders 第 9880 行同時檢查列與欄容量，卻只顯示合併訊息。已在模擬舊格式 XLS 工作表（256 欄）重現同一行錯誤：多 TNO × WT1～WT3 的欄數可超過舊格式容量。

新版在每個 LOT 建立輸出後、寫入任何資料前，先確認工作表具備現代 XLSX 容量。若來源範本／環境產生舊容量，先轉成 XLSX，必要時重開以啟用完整容量。暫存升級檔在發布前移除，仍只輸出一份正式報表。真正超限時分別指出列／欄、需要數量、可用容量、WT、測項欄數、分頁與檔案格式。

[本次容量驗證](Wafer-capacity-test-results.txt) 包含：原版第 9880 行錯誤重現、修正版 455 欄標頭寫入、FAX001#05 WT1～WT3／FAX002#05／FAX003#06 的隔離輸出，以及暫存檔清理。寬欄驗證只執行標頭寫入，不大量生成無關 Map。這是已重現的失敗條件；未取得設備 ASC，不能據此斷言使用者檔案一定屬於相同情況。若新版仍報錯，請保留新增的 required／available 容量數字。原生 Excel 2016／32-bit 的驗證限制同前。

## 產圖後編輯穩定性 v2.8.8

Box Plot 改用獨立隱藏儲存格快照作為所有系列的資料來源，不再把大量點陣列直接嵌入 SERIES 公式。每張圖使用兩份輪替快照（BP Data n，VeryHidden），更新時重用備份，不刪除快照工作表，避免 Excel 圖表快取／編輯參照失效；重複更新不持續增加來源分頁。

在 List 編輯數值或建立 Excel 表格，不會即時重建圖表或變更已保存統計；完成編輯後按 Generate / Refresh Box Plots 才更新。標題、座標軸與大小仍可編輯。更新期間暫停事件並防止重入，完成或失敗皆恢復原設定；先建好替代圖再移除舊圖。沒有數值時移除圖表，隱藏快照保留供穩定重用。

舊報表需要重建圖表才會套用：開啟新版工具及舊報表，在新版 Config 按 Sort Maps 重新連結按鈕，再到需要的 List 按 Generate / Refresh Box Plots，完成後儲存。也可用新版工具重新匯入 ASC。預設仍不產圖。

[本次必要驗證](Chart-editing-test-results.txt) 在本機 Office 16.0／64-bit Excel 驗證 11,101 筆含 Fail 的樣本、2,000 個繪製離群點、ListObject 表格編輯、圖表標題／軸／大小修改、存檔重開及重複更新。使用 Excel 物件模型執行；使用者原本的互動式閃退未在本機重現，因此這是已驗證的穩定性修補，不能保證涵蓋所有 Excel／增益集環境。數值離群點、紅色過量程 Fail、樣本數、Y 軸 0 起點及其他格式維持。

## 原報表內部跳轉 v2.8.9

Back to Index 與 Go to List 改成報表內部的形狀超連結，OnAction 留白，不再呼叫外部工具巨集。因此工具檔關閉時也能使用，不會為了跳轉而開啟只有 Config 的工具活頁簿。Back to Index 指向同一報表的 Index；Map 的 Go to List 依 Import Index 指向同 LOT／TNO／WT／型態的 List 區塊。

**修復既有報表：**同時開啟 v2.8.9 工具與報表，在工具 Config 按 Sort Maps，再儲存報表。這會替換舊的兩種導覽按鈕；不需要重新匯入 ASC。新產生的報表已直接使用內部跳轉。Apply Colors 與 Generate / Refresh Box Plots 仍是分析巨集，使用它們時需開啟工具。

[必要驗證](Internal-navigation-test-results.txt) 涵蓋新報表／舊報表修復、存檔重開、工具完全關閉、跨 LOT 同片號及不同 WT；跳轉前後活頁簿數不增加，也不開啟 Config。使用原生 Excel 內部超連結 Follow 驗證，未額外重跑無關分析測試。


## 量測單位與 Map 導覽 v2.8.10

- CURRENT 的 ASC 來源新增 A。Config 仍可選 mA 或 uA，留白預設 uA。1 A 換算成 1,000 mA 或 1,000,000 uA。連續星號（例如 `**** A`）仍標為過量程 Fail；其他缺值符號顯示 -。
- VMIN 接受 V、mV、uV，不分大小寫，輸出統一為 V。換算後沿用 99.99（Pass）與 -99.99（-）的顯示規則。
- **Back to Index** 與 **Go to List** 改用報表內的儲存格超連結。前者指向當前報表的 Index，後者從 Map 指向同 LOT／TNO／WT／量測型態的 List 區塊。工具關閉時仍可使用這兩個連結。

**修復既有報表：**同時開啟新版工具與既有報表，在工具的 Config 按 **Sort Maps**，再儲存報表。此操作會替換舊導覽形狀及表單按鈕。Apply Colors 與 Generate / Refresh Box Plots 仍由工具提供。

[本次驗證](Units-navigation-test-results.txt) · [Windows Excel 驗證腳本](check_units_navigation.ps1)。已檢查 VBA 換算規則、XLSM 內嵌原始碼及範例 XLSX 的連結目的地。Windows 桌面 Excel 的巨集執行與實際滑鼠點擊尚未驗證。範例 XLSX 從 v2.8.9 的多 LOT 報表更新導覽，保留原量測資料。


## 報表檔名自動進版 v2.8.11

同一輸出目錄中，LOT／WT／片數／日期組成的基礎檔名相同時，報表依序命名為 `_v001.xlsx`、`_v002.xlsx`、`_v003.xlsx`。版號以仍存在的同名輸出資料夾為準，日期或基礎檔名不同時各自計算。舊版產生的無版號報表可保留，第一次使用新版仍從 `_v001` 開始。

報表完成儲存後才發布。若兩次執行同時取到同一版號，後發布者會改用下一個可用版號，保留原報表。每次執行仍只輸出一份 XLSX。

[驗證結果](Report-version-test-results.txt) · [Windows Excel 驗證腳本](check_report_versions.ps1)


## Excel 同名儲存錯誤修正 v2.8.12

修正 VBA 13940 的 Excel 1004 同名錯誤。報表先用獨立的暫存檔名儲存，關閉後才改為正式版號。正式檔名也會略過目前 Excel 已開啟的同名活頁簿或增益集，即使它們位於其他目錄。既有報表可保持開啟。

[驗證結果](Report-version-test-results.txt) · [Windows Excel 驗證腳本](check_report_versions.ps1)
