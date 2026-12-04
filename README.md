# SRAM Wafer Measurement v1.9.2

從 SRAM 設備 ASC 匯入 FCNTD、CURRENT 與 Vmin，依完整 LOT ID 產生 Excel 報表。每份報表包含 有量測資料的 wafer 分頁（依 #01～#25 排序）、各 TNO × WT 的自訂 5 × 5 wafer map，以及可回查來源檔及行號的明細。

## 下載

- [Excel VBA 工具（.xlsm）](https://github.com/LienHC/sram-wafer-measurement/releases/download/v1.9.2/SRAM_Wafer_Measurement_v1.9.2.xlsm)
- [範例報表（DEMO.A，.xlsx）](https://github.com/LienHC/sram-wafer-measurement/releases/download/v1.9.2/DEMO.A_v1.9.2.xlsx)
- [完整套件（含 VBA、模擬 ASC、範例報表與驗證腳本）](https://github.com/LienHC/sram-wafer-measurement/releases/download/v1.9.2/SRAM_Wafer_Measurement_v1.9.2.zip)
- [VBA 原始碼](Measurement.bas) · [Excel 測試結果](Test-results.txt) · [版本紀錄](CHANGELOG.md)

## 使用方式

1. 用桌面版 Excel 開啟工具，依公司巨集政策啟用 VBA。
2. 在 Config 第 5 列起設定 TNO、Unit、Item name。預填 500～502 供模擬檔使用。程式依 ASC 標籤辨識量測型態。B 欄僅指定電流的輸出單位，留白使用 uA；C 欄為描述，欄寬 120。
3. 按 **Import and Analyze**，一次選取一或多個 ASC。工具會在第一個所選 ASC 的資料夾內自動建立獨立報表目錄，完成時顯示完整路徑。相同 LOT 的各 wafer 可各有 1～3 個 STEP，依 STEP 數字排序為 WT1～WT3。
4. 從 Import Info 核對來源檔與 WT，從 Import Index 查看 TNO 對應欄位；Records 保存明細。wafer 分頁第 2 列標示 WT，第 3 列只顯示電流單位，第 4 列顯示數字 TNO，儲存格註解保留 item name。各 WT 的 CAT 取自 TNO 1000 的 CATLST，以第一個 1 的位置判定，缺值留白。

## 量測與核對

完整 TNO 數字必須一致。相同 chip、WT、TNO 的相同直接量測值合併，原始記錄仍逐筆保留；相異值會提示衝突。缺值留白。僅讀取 CURRENT、FCNTD 與 VMIN 三種量測。只有 VMIN 套用特殊值底色：99.99 輸出淺藍底 Pass，-99.99 輸出灰底 -，其餘照原值輸出。

以 [4 份模擬 ASC](examples/) 執行原生 Excel 驗證。可用同組檔案核對 [DEMO.A 與 DEMO.B 報表](demo/)。實機 ASC 的欄位與單位寫法仍待設備樣本核對。
勾選的 ASC 缺少指定 TNO 時自動略過，明細列於 Import Warnings。僅為有量測的 WT × TNO 建立欄位與地圖，部分 wafer 缺項留白。零命中的 LOT 仍保留來源資訊。

Item name 可留白。相容的重複 TNO 依第一筆的位置合併，可由後列補上名稱。描述不同時採第一個非空白名稱。若同一電流測項的輸出單位衝突，提示會列出 TNO 和兩筆 Config 列號。

例如 Config 只填入 TNO 110，即讀取完整 TNO=110 段落中的 CURRENT=、FCNTD:、VMIN=，略過 TNO=1100 與其他數值欄位。同一 TNO 的不同量測分欄輸出。CURRENT 預設以 uA 輸出，亦可在 Unit 欄指定 mA 或 uA。

VMIN 統一以 V 輸出。例：580.0MV 或 580 mV 均為 0.58 V；有 V 或無單位的數值直接按 V 讀取。特殊值底色依換算後的電壓判定。

Wafer Map 使用前六碼 LOT 標題與格線。wafer 資料頁的各 WT CAT 由 C 欄開始排列。一般 VMIN 顯示數字；Records 保留可核對的原始記錄與換算數值。


Config 的 Sort Maps 按鈕依 TNO 數字、WT 數字升冪整理所有已開啟報表的 Map 分頁，執行後請儲存報表。新匯入報表自動套用相同排序。Config 第 1、2 列合併範圍涵蓋 A:D。

匯入時 Excel 左下角顯示階段進度與已用時間，完成視窗列出總耗時（hh:mm:ss）。進度依讀檔、建立及儲存階段計算。資料分頁與 Map 在前，Import Info、Import Index、Records、Import Warnings 等記錄頁排在最後。

匯入完成自動開啟各 LOT 報表。檔名範例 FAX841_WT1-WT3_2pcs_TNOdata_20261204.xlsx。檔名僅使用 LOT ID 前六碼、實際 WT 範圍、有效 wafer 分頁數及執行當天日期。

wafer 分頁凍結前四列與 X/Y/CAT 欄；Map 凍結標題列；Import Info 凍結前四列，其他記錄頁凍結欄頭。

Map borders 下方 D5:D29 改為自訂 wafer 片位，從 #01～#25 依列填入。D5 是矩陣左上角，D9 是第一排右上角，D29 是右下角。Map 採固定 5×5 片位；沒有量測的 wafer 位置保持空白。有量測晶粒才畫框線。空白設定自動補入尚未使用的 wafer，重複片號會提示列號。

CURRENT 後為 ****、####、---- 等無效值符號時，輸出 - 並繼續匯入，Records 保留原始 ASC。

FCNTD 與 VMIN 同樣支援 ****、####、---- 等符號值，輸出 - 並繼續匯入。
