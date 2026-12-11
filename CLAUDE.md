# MIS 轉 EFFECT 工具：維護說明

## 架構

- 單檔網頁 `index.html`，以 GitHub Pages 發布：https://stevetai0314-dot.github.io/mis-to-effect/
- `<script id="core">` 是純邏輯（`parseShip`、`nameConvert`、`stdColor`、`lineAmt`、`lineTax`、`toTCVN`、`effectRow` 等），不碰 DOM，最後有 `module.exports`，可以用 node 抽出來測試。
- 下面的 script 是畫面（上傳、編輯、合計對帳、複製、會計科目切換、標準色表、對照表、學習紀錄）。
- 對照表（`m2e_dict2`，key＝S|客戶|出貨單品名|計價單位）、標準色表（`m2e_std`）、科目（`m2e_tk2`）、稅率（`m2e_rate`）、學習紀錄（`m2e_log2`）存在瀏覽器 localStorage；對照表換電腦靠匯出／匯入 JSON 檔。

## 資料來源：MIS 出貨單（交貨單）

2026-12 起改讀出貨單，不再讀受訂單（受訂單會隨陸續出貨變動，拿不到剩餘待出貨量）。出貨單沒有料號，品號、品名從品名文字推：

- 品名例：`25mm0.22勾`、`57mm毛面無邊`、`38mm0.22勾無邊 耐酚黃`、`110mm毛`
- 寬度 `NNmm`；`勾` → A／gai；`毛面`、`毛` → B／bông；`無邊` → X／KB；`背膠`、`不刷毛`、`TN` 照下面規則
- `0.22勾` 當一般勾；`耐酚黃` 照一般品號帶出，標「請確認」（EFFECT 寫法待確認）
- 顏色用色號查標準色表（`STD_DEFAULT`，助理可在設定區改）；D000 客戶色留空白
- 總價、稅額逐列四捨五入成整數 VND（MIS 合計也是這樣算，不取整會對不上）
- 會計科目逐列判斷：品名有 `(TW)`（全形半形都可）＝進口再賣 131／33311／6322／1561（`isImport`），其餘一般 131／33311／6322／1552；畫面「進口」欄可手動改

## 貼上（不經檔案）

同事在遠端電腦開 MIS，檔案傳不回來，所以第 1 步也能在 Excel 按 Ctrl+A、Ctrl+C 後貼進框框。`pasteRows` 把 TSV 轉成跟讀檔一樣的二維陣列再丟 `parseShip`：
- 以「客戶訂單號碼」那格對齊到第 1 欄（沒從 A 欄選也行）
- 數字是 Excel 顯示的字，自動判斷英式（1,651.00）或越式（1.651,00）千分位／小數點（`numLocale`）
- 讀錯時靠合計對帳抓出來

## EFFECT 品號規則

- 計價單位是「碼」→ 加 `Y` 前綴；「公尺」→ 不加。
- 接寬度 + 面別（例：`Y38A`）。
- 無邊加 `X`；TN 帶加 ` TN`。
- 尾號：一般 `001`、背膠 `0002`、不刷毛 `0001`。

## EFFECT 品名規則

`Đai dán gai/bông [bôi keo] [không đánh lông] 寬度 mm [TN] [KB]`

- gai = 勾面、bông = 毛面；bôi keo = 背膠；không đánh lông = 不刷毛；KB = 無邊。
- 輸出時由 Unicode 轉成 TCVN3（`toTCVN`）。

## 已知例外

- 127mm 無邊在 EFFECT 歷史資料是 `Y127B 001`（不加 X、品名不加 KB）。
- 部分客戶有專屬尾號（如 `25A 460`、`20B TN 027`），規則推不出來，靠對照表處理，不要硬寫進規則。

## 規則修正來源

使用者在頁面「學習紀錄」按「複製學習紀錄」得到的 TSV（系統預設 → 修正後）。依此修改 `nameConvert` / 標準色表；只出現在單一客戶的特例優先留給對照表。

## 修改後的測試方式

用 node + `xlsx` 套件載入 core script，拿真實出貨單 `.xls` 跑 `parseShip` / `nameConvert` 確認結果，並確認合計和出貨單底部「合計」一致：

```js
// test.js（放在 repo 外或不要 commit 出貨單檔）
const fs = require('fs'), XLSX = require('xlsx');
const html = fs.readFileSync('index.html', 'utf8');
const src = html.match(/<script id="core">([\s\S]*?)<\/script>/)[1];
const m = { exports: {} };
new Function('module', src)(m);
const core = m.exports;
// parseShip 吃二維陣列（每列一個陣列）
const wb = XLSX.readFile(process.argv[2]);
const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
const parsed = core.parseShip(rows);
console.log(parsed);
// 再對每個項次呼叫 core.nameConvert，比對預期品號／品名
```

執行：`node test.js 出貨單.xls`（`.xls` 放在 repo 外）。

## 規則

- `.xls` / `.xlsx` 出貨單、受訂單與發票檔含客戶資料，**絕對不能 commit**（已列入 `.gitignore`）。
