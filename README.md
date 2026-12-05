# 潮汐警戒線 Tidebreak

2D 橫向卷軸射擊網頁遊戲（十關），排行榜使用 Google 試算表 + Google Apps Script。

| 檔案 | 說明 |
|---|---|
| `Tidebreak.html` | 遊戲本體（單一檔案，圖片音效都已內嵌，約 7 MB）。GitHub 網頁因為檔案太大不會顯示內容，這是正常的。 |
| `config.js` | **排行榜設定**：GAS 網址與排行榜版本。要換網址只改這個小檔案，不用動 `Tidebreak.html`。 |
| `index.html` | 打開網站首頁時自動跳到 `Tidebreak.html`。 |
| `gas/Code.gs` | 貼到 Google 試算表 Apps Script 的排行榜程式。 |

## 開啟 GitHub Pages

Settings → Pages → Source 選 **Deploy from a branch**，Branch 選 `main`、資料夾 `/ (root)` → Save。
約 1 分鐘後網址為 `https://btosichen.github.io/Tidebreak/`。

## 修改排行榜網址

在 GitHub 點 `config.js` → 右上鉛筆圖示 → 修改 `gasUrl` → Commit changes。

## 注意：GAS 版本

`config.js` 的 `gameVersion` 是 `tidebreak-10stage-1.1`。Apps Script 裡的 `Code.gs` 必須是 `gas/Code.gs` 這一版（`GAME_VERSIONS` 內有 `tidebreak-10stage-1.1`），否則上傳成績會出現「gameVersion 不正確」。更新 Code.gs 後要到「部署 → 管理部署作業 → 編輯 → 版本：新版本 → 部署」，網址不變。

## 操作

A/D 或 ←→ 移動、W/↑ 向上瞄準、空白鍵跳躍、J 射擊（貼身自動刀攻）、K 救援／上下車、Q/E 換武器、1–6 直接選武器、Esc 暫停。手機橫放使用畫面按鍵。
