# SRAM Wafer Measurement v2.7.0

從 SRAM ASC 依完整 TNO 匯入 CURRENT、FCNTD、VMIN。每次執行只產生一份 Excel 報表，所有選取的 LOT 與 wafer 資料集中在同一份活頁簿。

## 下載

- [Excel VBA 工具](https://github.com/LienHC/sram-wafer-measurement/releases/download/v2.7.0/SRAM_Wafer_Measurement_v2.7.0.xlsm)
- [多 LOT 範例報表](https://github.com/LienHC/sram-wafer-measurement/releases/download/v2.7.0/Combined_LOT_Report_v2.7.0.xlsx)
- [完整套件](https://github.com/LienHC/sram-wafer-measurement/releases/download/v2.7.0/SRAM_Wafer_Measurement_v2.7.0.zip)
- [VBA 主模組](Measurement.bas) · [磁碟暫存類別](RecordStore.cls) · [測試結果](Test-results.txt) · [版本紀錄](CHANGELOG.md)

## 設定與操作

1. 使用桌面 Excel 開啟工具並依公司政策啟用 VBA。
2. Config 第五列起，A 欄填 TNO，B 欄選填電流輸出單位 mA 或 uA，留白預設 uA。C 欄 Item name 為選填說明，欄寬 120。
3. D 欄 Map borders 下方 D5:D29 預設留白。可填 #01～#25 作為 wafer 排序優先順序，由上到下讀取。這份清單獨立於 A:C 的 TNO 設定。
4. 按 Import and Analyze，多選 ASC。只開啟一次選檔視窗。結果存到第一份 ASC 所在目錄下的新報表資料夾，完成後自動開啟唯一的一份報表。
5. Sort Maps 可按 TNO 數字與 WT 數字升冪整理已開啟報表的地圖分頁。
6. Map 按 Box Plot，會在同一分頁下方建立／更新各 wafer 的箱形圖；請保持工具 .xlsm 開啟。完成後儲存報表以保留圖表。

## 地圖與分頁

地圖只排列當前 TNO、WT、量測有資料的 wafer，沒有資料的片號會略過，排列中不保留缺片位置。手動填入的片號優先，其餘有效片號按升冪接續。每排最多五片，圖與圖之間無空白儲存格。依已匯入晶粒與 CATLST 座標保留 wafer 外形框線，該測項缺值仍保留空白格。

單一 LOT 使用 #01、T110 WT1 等分頁名稱。多 LOT 使用 L01_、L02_ 等前綴，原始含子批 LOT ID 可從各 LOT 的 Import Info 核對。同片號跨 LOT 會保留為不同分頁與地圖。

wafer 明細凍結前四列及 X/Y/CAT 欄，第 2 列標 WT 與量測，第 3 列僅電流欄標 uA/mA，第 4 列為數字 TNO，item name 放在註解。Map 凍結標題列。Import Info、Import Index、Records、Import Warnings 等記錄頁排在最後。

## 量測與來源核對

- 精確比對完整 TNO。設定 110 可讀取 TNO=110，略過 TNO=1100。
- CURRENT 依原始 mA/uA 換算。FCNTD 為 Fail Bit Count。
- VMIN 統一以 V 的數值輸出，例如 580.0MV 為 0.58。99.99 顯示淺藍底 Pass，-99.99 顯示灰底 -。
- 三種量測遇到 ****、####、---- 等符號值時輸出 -，繼續處理後續資料。Records 保留 ASC 原文、來源檔、行號及量測型態。
- 缺少指定 TNO 時略過並記錄在 Import Warnings。資料矛盾或檔頭錯誤時會提示來源，驗證失敗不留下半份報表。
- CAT 取自 TNO=1000 的 CATLST，按第一個 1 的位置判定，依各 WT 保留。
- 左下狀態列顯示階段進度與耗時，完成訊息列出總耗時。

## 檔名

LOT 顯示與輸出檔名均使用前六碼。單一 LOT 例如 FAX841_WT1-WT3_2pcs_TNOdata_20261204.xlsx。多 LOT 例如 FAX841_WT1-WT2_2lots_3pcs_TNOdata_20261204.xlsx，前綴取第一份來源檔的 LOT 前六碼，片數為所有 LOT 的有效 wafer 總數。完整 LOT ID 保存在報表內供核對。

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
- #Wafer 的 LOT／Wafer 標題合併 A1:C1，WT 摘要合併 A2:C2，第四列預設開啟篩選。各 WT 數值與 CAT 欄維持原有資料位置。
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

## Box Plot 與加粗介面 v2.7.0

Map 第一列標題改為 20 號粗體並加完整中等粗實線框；片號標題、座標、Chip 數值、Color Range 及兩個按鈕均使用粗體。原有字級、矩陣間距、100% 比例、數值顯示與 Color Range 連動沿用先前設定。

每張 Map 新增 Box Plot 按鈕，圖表只使用該 Map 當前有數值的 wafer。空白、Pass、-、錯誤值及文字不計入統計，實際 0 與負值保留。同 wafer 的每個有效晶粒值只計一次，不按 ASC 重複出現次數加權。圖表顯示於 Map 下方，再按一次即以當前資料更新同一張圖，避免不斷新增圖表；若沒有數值則移除舊圖並提示。

- 藍色框：Q1～Q3；橘色線：Median；灰色鬚線：1.5 IQR 範圍內的最外側實際值。
- 四分位採 inclusive 線性插值，對應 QUARTILE.INC。Q1 - 1.5×IQR、Q3 + 1.5×IQR 以外的資料為離群值，以橘色圓點標示。
- X 軸僅列出有效 wafer，不保留缺片位置；Y 軸涵蓋實際最小／最大值，以 1／2／2.5／5×10 的步距自動調整刻度，並處理單值與全 0 資料。
- 所有有效數值均參與統計。大量離群值時，每片最多繪出 2,000 個按排序位置等距抽樣的點，圖表標題標示實際繪出／離群值總數；統計不使用抽樣值計算。
- Box Plot Data 是隱藏的統計分頁，可在 Excel「取消隱藏」後核對 Map、Wafer、N、Min、Q1、Median、Q3、Max、兩側 Whisker、IQR、Fence、Outliers 與 Shown outliers。記錄頁及此統計分頁仍排在最後。

Box Plot 與 Apply Colors 均呼叫工具 .xlsm 中的巨集，使用時需保持工具開啟；工具更名後可按 Sort Maps 重新連結兩個按鈕。圖表儲存於結果 .xlsx 中，工具關閉後仍可檢視已儲存的圖表。下載範例的 L01_T502 WT1 已附一張由原有模擬資料產生的 Box Plot。

### Excel 2016 相容方式

使用標準 XY Scatter 系列繪製箱形與鬚線，不呼叫新版統計圖的 xlBoxwhisker、AddChart2 或動態陣列公式。Microsoft 的 [可用圖表類型](https://support.microsoft.com/en-au/excel/available-chart-types-in-office) 與 [VBA 圖表型態](https://learn.microsoft.com/en-us/office/vba/api/excel.xlcharttype) 可供參考。每片最多七個系列，25 片加標籤共 176 系列；原始 Map 讀取仍以有界批次進行，排序時僅保留當前單片的 Double 陣列。

已在本機 Office 16.0／64-bit Excel 驗證，尚無獨立 Excel 2016／32-bit 安裝環境可實機確認。測試包含已知四分位與鬚線、負值、0、單值、無值、25 片、13,000 筆資料與離群點顯示上限、按鈕更新及儲存重開。

[Box Plot 驗證結果](Box-plot-test-results.txt) · [驗證腳本](check_box_plot.ps1)

![Per-wafer Box Plot](Box-plot-preview.png)
