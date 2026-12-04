# SRAM Wafer Measurement v1.1.1

從 SRAM 設備 ASC 匯入 FCNTD、CURRENT 與 Vmin，依完整 LOT ID 產生 Excel 報表。每份報表包含 有量測資料的 wafer 分頁（依 #01～#25 排序）、各 TNO × WT 的 5 × 5 wafer map，以及可回查來源檔及行號的明細。

## 下載

- [Excel VBA 工具（.xlsm）](https://github.com/LienHC/sram-wafer-measurement/releases/download/v1.1.1/SRAM_Wafer_Measurement_v1.1.1.xlsm)
- [範例報表（DEMO.A，.xlsx）](https://github.com/LienHC/sram-wafer-measurement/releases/download/v1.1.1/DEMO.A_v1.1.1.xlsx)
- [完整套件（含 VBA、模擬 ASC、範例報表與驗證腳本）](https://github.com/LienHC/sram-wafer-measurement/releases/download/v1.1.1/SRAM_Wafer_Measurement_v1.1.1.zip)
- [VBA 原始碼](Measurement.bas) · [Excel 測試結果](Test-results.txt) · [版本紀錄](CHANGELOG.md)

## 使用方式

1. 用桌面版 Excel 開啟工具，依公司巨集政策啟用 VBA。
2. 在 Config 第 5 列起設定 TNO、Type、Unit、Item name。預填 500～502 供模擬檔使用。DC 可用 mA 或 uA，FBC 使用 NA，VMIN 使用 V。
3. 按 **Import and Analyze**，一次選取一或多個 ASC。工具會在第一個所選 ASC 的資料夾內自動建立獨立報表目錄，完成時顯示完整路徑。相同 LOT 的各 wafer 可各有 1～3 個 STEP，依 STEP 數字排序為 WT1～WT3。
4. 從 Import Info 核對來源檔與 WT，從 Import Index 查看 TNO 對應欄位；Records 保存明細。每張資料頁及 map 都可在 B2、D2 設定低、中區間上限，請將 B2 設為小於或等於 D2。

## 量測與核對

完整 TNO 數字必須一致。相同 chip、WT、TNO 的相同直接量測值合併，原始記錄仍逐筆保留；相異值會提示衝突。缺值留白。Vmin 可直接讀值，或按 ASC 原始順序分析 FBC0 sweep，各筆 FCNTD 須同行帶 VDD 或 VOLTAGE。全程無 fail 輸出淺藍底 99.99；最後一筆仍有 fail 輸出灰底 -99.99；其餘取 FCNTD 為零的最低實測電壓。

以 [4 份模擬 ASC](examples/) 執行原生 Excel 驗證。可用同組檔案核對 [DEMO.A 與 DEMO.B 報表](demo/)。實機 ASC 的欄位與單位寫法仍待設備樣本核對。
勾選的 ASC 缺少指定 TNO 時自動略過，明細列於 Import Warnings。僅為有量測的 WT × TNO 建立欄位與地圖，部分 wafer 缺項留白。零命中的 LOT 仍保留來源資訊。
