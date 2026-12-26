# GridGumshoe（繁體中文摘要）

**試算表的偵探。** 指向 `.csv`、`.xlsx` 或 `.xlsm` 檔案，抓出讓
數字說謊的安靜錯誤：總計加不起來、公式錯誤、循環與斷裂參照、
公式裡寫死的 magic number、被 `SUM` 默默算進去的隱藏列、以及
連到其他活頁簿的外部連結。共 20 項檢查，含總計／合計／小計
標籤（含營業/投資/籌資活動現金流量；淨流出/淨減少為正值幅度）、
UTF-8（含 BOM）、UTF-16/UTF-32（需 BOM）、Big5/CP950、
GB18030、Shift_JIS、EUC-KR、cp1252 等編碼 CSV、
歐式小數逗號、`NT$1,200`/`NTD` 等貨幣格式、中文數字金額。

零相依：Python 3.9+ 標準函式庫（CI 測 3.9/3.12/3.13）、
檢查器為單一檔案（repo 另附 skill 副本，CI 保證逐字相同）。不上網、無
telemetry、不需帳號，檔案不會離開你的機器，工具也永遠不修改
輸入檔。

需先安裝 Git（macOS 內建 git 可能是 Command Line Tools
stub）與真正的 Python 3.9+。

## 安裝與使用

```bash
git clone --branch v0.1.0 https://github.com/nowpa/gridgumshoe.git
cd gridgumshoe
python3 gridgumshoe.py examples/messy.csv   # exit 1：3 errors、1 warning
python3 gridgumshoe.py examples/clean.csv   # exit 0
python3 gridgumshoe.py budget.xlsx --format json
```

Windows 請把 `python3` 換成 `py -3`（Store stub 不能跑），
需先裝 python.org 的 Python 3.9+；安裝釘版與更新方式見英文版
Install 章節（[README.md#install](README.md#install)）。

## Exit code

Exit code：`0` 乾淨或低於 `--fail-on` 門檻、`1` 有達到
`--fail-on` 嚴重度的發現、`2` 檔案讀不了、參數錯誤或檔案無任何儲存格——可直接
放進 CI 或 pre-commit hook。乾淨僅代表 20 項檢查未觸發，
不證明數字正確（clean is not an audit）。

限制摘要：`FIELDVALUE` 與 entity 欄位存取（`A1.Price`、`A1.[52 Week High]`）讀取檔案外的連結實體資料，只揭露（`external-link`／`unresolved-reference`）不重算，死分支與 defined name 背後亦然；`#FIELD!`／`#CALC!` 等現代錯誤字面值照常重算。加密／密碼保護的活頁簿 exit `2`；無 config 或
suppression 機制，誤報無法在檔內抑制；不讀 `.xls` 或
Google Sheets。完整限制見英文版 [Known limitations](README.md#known-limitations)。

報告輸出僅英文（標籤辨識支援繁中與簡體中文標籤）。完整文件（20 項檢查表、已知限制、競品比較、安全模型）以英文版
[README.md](README.md) 為準；本頁為摘要，如有出入以英文版為準。
問題回報見 [SUPPORT.md](SUPPORT.md) 與 GitHub issues。
注意：本工具**不在 PyPI 上**，請勿 `pip install gridgumshoe`
（那不是本專案）；請依英文版 Install 章節 clone tag 或下載
Release zip。本專案以 AI 輔助開發，發現與修復均以 paired
must-flag / must-stay-clean 測試驗證後才發布，維護者負責
最終內容（見英文版 AI-assistance disclosure）。

授權：MIT，見 [LICENSE](LICENSE)。
