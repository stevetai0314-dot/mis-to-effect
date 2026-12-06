# MIS 轉 EFFECT 工具：維護說明

## 架構

- 單檔網頁 `index.html`，以 GitHub Pages 發布：https://stevetai0314-dot.github.io/mis-to-effect/
- `<script id="core">` 是純邏輯（`parseSEDO`、`ruleConvert`、`inferColor`、`toTCVN`、`effectRow` 等），不碰 DOM，最後有 `module.exports`，可以用 node 抽出來測試。
- 下面的 script 是畫面（上傳、選客戶、勾項次、編輯、複製、對照表、學習紀錄）。
- 對照表與學習紀錄存在瀏覽器 localStorage，換電腦靠「匯出對照表／匯入對照表」。

## MIS 料號格式

`C` + 寬度 4 碼（`0380` = 38mm）+ 面別（`A` 勾 / `B` 毛 / `E` 鬆緊帶）+ 品質碼（`1` 一般 / `A` = TN 帶 / `2` 不刷毛 / `4` 軟勾）+ 耐酚黃或 FR（`Y` / `F` / `N`）+ … + 尾碼（`X` = 無邊）。

- 料號含 `9S` 表示背膠。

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

使用者在頁面「學習紀錄」按「複製學習紀錄」得到的 TSV（系統預設 → 修正後）。依此修改 `ruleConvert` / `inferColor`；只出現在單一客戶的特例優先留給對照表。

## 修改後的測試方式

用 node + `xlsx` 套件載入 core script，拿真實受訂單 `.xls` 跑 `parseSEDO` / `ruleConvert` 確認結果：

```js
// test.js（放在 repo 外或不要 commit 受訂單檔）
const fs = require('fs'), XLSX = require('xlsx');
const html = fs.readFileSync('index.html', 'utf8');
const src = html.match(/<script id="core">([\s\S]*?)<\/script>/)[1];
const m = { exports: {} };
new Function('module', src)(m);
const core = m.exports;
// parseSEDO 吃二維陣列（每列一個陣列）
const wb = XLSX.readFile(process.argv[2]);
const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
const parsed = core.parseSEDO(rows);
console.log(parsed);
// 再對每個項次呼叫 core.ruleConvert，比對預期品號／品名
```

執行：`node test.js 受訂單.xls`（`.xls` 放在 repo 外）。

## 規則

- `.xls` / `.xlsx` 受訂單與發票檔含客戶資料，**絕對不能 commit**（已列入 `.gitignore`）。
