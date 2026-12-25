# GridGumshoe（繁體中文摘要）

**試算表的偵探。** 指向 `.csv`、`.xlsx` 或 `.xlsm` 檔案，抓出讓
數字說謊的安靜錯誤：總計加不起來、公式錯誤、循環與斷裂參照、
公式裡寫死的 magic number、被 `SUM` 默默算進去的隱藏列、以及
連到其他活頁簿的外部連結。共 14 項檢查，含總計／合計／小計
標籤、Big5/CP950 與 UTF-16 CSV、`;` 分隔的歐式小數逗號、
`NT$1,200` 等貨幣格式。

零相依：Python 3.9+ 標準函式庫、單一檔案。不上網、無
telemetry、不需帳號，檔案不會離開你的機器，工具也永遠不修改
輸入檔。

```bash
git clone https://github.com/nowpa/gridgumshoe.git
cd gridgumshoe
python3 gridgumshoe.py examples/messy.csv   # exit 1：3 errors、1 warning
python3 gridgumshoe.py examples/clean.csv   # exit 0
python3 gridgumshoe.py budget.xlsx --format json
```

Exit code：`0` 乾淨、`1` 有達到 `--fail-on` 嚴重度的發現、
`2` 檔案讀不了或參數錯誤——可直接放進 CI 或 pre-commit hook。

完整文件（14 項檢查表、已知限制、競品比較、安全模型）以英文版
[README.md](README.md) 為準；本頁為摘要，如有出入以英文版為準。
授權：MIT，見 [LICENSE](LICENSE)。
