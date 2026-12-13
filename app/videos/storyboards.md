# Trim2Sort 示範影片（三支）

共同規格：1920×1080、30 fps、無旁白、無音軌、繁體中文字幕（每行 ≤16 字、最多兩行、不以標點結尾、每則 ≥3 秒）、深色、
以程式的畫面截圖加鏡頭動作為主。截圖是 `ui_preview.py` 的示意資料畫面，不是真的在跑。
用字精簡專業，不用驚嘆號與口號，中文介面用「Primer」。字幕的每一句都要能在 `app/src/ui/help_cards.py` 或根目錄 `README.md` 找到出處；不寫沒量過的效果。
片頭卡約 3 秒、片尾卡約 4 秒；片尾卡指向下一支。

## 製作方式

需要 Node.js 22 以上與 FFmpeg（已在 PATH）。以下指令都在 `app/videos/` 底下（截圖那一行在 `app/`）。
```
npm install                                             # 取得 GSAP 並複製成 lib/gsap.min.js（不進 git；GSAP 授權為 standard no-charge，不提交檔案）
(在 app/) 依 shots.txt 重新產生截圖（PowerShell）:  $env:QT_SCALE_FACTOR='4'; Get-Content videos\shots.txt -Encoding UTF8 | Where-Object { $_ -and -not $_.StartsWith('#') } | ForEach-Object { $v,$s = $_ -split ' '; uv run python scripts/ui_preview.py --state $s --lang zh --size 900x540 --out videos\$v\shots | Out-Null; Move-Item -Force videos\$v\shots\${s}_zh_900x540.png videos\$v\shots\$s.png }
node run.mjs 01-ngs-flow check                          # lint + 版面 + 時間軸檢查，零 error 才 render
node run.mjs 01-ngs-flow render                         # 輸出 out/01-ngs-flow.mp4（約 1 分鐘）；snapshot --at 5,12 可只抽指定秒數的 PNG
```
`run.mjs` 是唯一入口：固定 `hyperframes@0.10.39`、關閉遙測、只放行 check／lint／preview／render／snapshot（沒有 share、publish）。
它把 `lib/` 與該影片資料夾複製到 `.stage/<影片>/` 再執行，因為 HyperFrames 以 composition 所在資料夾為專案根，不能用 `../lib`。
截圖用 `QT_SCALE_FACTOR=4` 配 900×540 視窗，得到 3600×2160（5:3），影片裡以 1800×1080 擺放，推近 2 倍仍是原生解析度。

## 元件與慣例（給影片二、三；範例見 `01-ngs-flow/index.html`）

- 一支影片 = `NN-名稱/index.html` + `shots/*.png`；樣式與元件只用 `lib/theme.css`、`lib/components.js`，不複製、不在影片內另寫元件。新增狀態就在 `shots.txt` 加一行。
- 結構：根 `<div id="root" data-composition-id="main" data-duration=總秒數 data-fps="30">` 內，每個場景一個 `<section class="clip scene" data-start data-duration data-track-index style="z-index:遞增">`，另有 `s-caps`（字幕層，z-index:50）與 `s-caps-top`（上方字幕層，z-index:51，用不到可省）。
- 場景銜接：場景 n 的 `data-start` = 場景 n-1 的開始 + 要停的秒數；場景 n-1 的 `data-duration` = 到下一場景開始 + 0.4（讓下一個 0.4 秒淡入完全蓋上來）。不要淡出再淡入，會露底色。
- `T2S.card(tl, el, {t, dur, kicker, title, sub, first, fadeOut})`：片頭 `first:true, fadeOut:"text"`（dur 設成下一場景開始淡入的時間）；片尾 `fadeOut:false`。
- `T2S.shot(tl, el, {t, dur, src, fadeIn})` 回傳 `s`：`s.start({fx,fy,zoom})` 場景一開始的鏡頭（接前一場景的鏡頭時填同值）；`s.camera(at, {fx,fy,zoom,dur})` 把 (fx,fy) 移到畫面中心；`s.box({at, ...T2S.R(x0,y0,x1,y1), until})` 框線；`s.cursor({at, from:[fx,fy], to:[fx,fy], dur, zoom, click})` 游標，`zoom` 要等於當時的鏡頭倍率。
- 座標：一律是截圖的比例。懶得換算就在「縮成 1200×720 的預覽圖」上量像素：`T2S.P(x,y)` 回 `[fx,fy]`，`T2S.R(x0,y0,x1,y1)` 回框的 `{fx,fy,fw,fh}`；`ffmpeg -i shots/x.png -vf scale=1200:-1 預覽.png` 產生預覽圖並實際看一遍再量。
- 鏡頭：zoom 1.25–2.0，`power2.inOut`，推完才畫框（框的 `at` ≥ 鏡頭開始 + dur）；每個鏡頭一個焦點；zoom>1 時鏡頭會被夾在截圖邊內（不露邊），所以靠近截圖邊緣的目標無法置中。
- 字幕：`T2S.captions(tl, $("s-caps"), [{at, dur, text, top}], $("s-caps-top"))`，`text` 用 `\n` 分行；建構時會檢查每行 ≤16 字（英數也各算一字）、≤2 行、不以標點結尾、≥3 秒、不重疊，違反就丟錯讓 check 失敗。字幕在畫面下方（離底 96 px）會蓋住被講的東西時，該則加 `top:true`（改放離上緣 96 px，要有 `s-caps-top` 層）。
- 字幕停留：check 的 `line_unread` 要求約 0.5 秒 + 每詞 0.3 秒；兩行 28 字左右給 3.4–3.6 秒。
- 最小範例：
```js
const s = T2S.shot(tl, $("s-2"), { t: 10.4, dur: 8.0, src: "shots/ngs-partial.png" });
s.start({ fx: 0.6, fy: 0.25, zoom: 1.35 });                       // 接上一場景的鏡頭
s.camera(14.1, { fx: T2S.P(727,288)[0], fy: T2S.P(727,288)[1], zoom: 1.5, dur: 0.9 });
s.box({ at: 15.0, ...T2S.R(301,254,1153,322), until: 17.8 });
T2S.captions(tl, $("s-caps"), [{ at: 14.6, dur: 3.4, text: "樣本要成對的 R1、R2\n配不上對的會擋下分析" }], $("s-caps-top"));
```
- 踩過的坑：①`.cap.top` 用負的 `top` 放在下方字幕層裡，算圖時整則消失（原因沒查出來），所以上方字幕是獨立的 section；②`.scene` 的 `top:0` 會讓字幕層的 `bottom` 失效，字幕貼到畫面最底（theme.css 已處理）；③CSS 漸層在 H.264 會有色帶，卡片底圖用預先抖色的 `card-bg.png`；④`window.__timelines["main"] = tl` 的 key 必須等於 `data-composition-id`；⑤不能用 `../`，不能用隨機、真實時間、CSS transition；⑥`check` 的 `font_face_local_only`、`film_silent`、`timeline_track_too_dense` 是已知的警告（字型用本機的 Segoe UI／微軟正黑體，只在 Windows 算圖；影片刻意無聲）；⑦render 或 check 異常結束後 `.stage` 可能被殘留的 chrome-headless-shell 鎖住，先結束它再重跑；⑧每次 render 後抽幀逐張看（字幕有沒有蓋住重點、框有沒有對準、轉場有沒有閃黑），不要只看 check 通過。

## 影片一：NGS 分析流程（85 秒，已完成）

截圖狀態：`ngs-empty`、`ngs-partial`、`ngs-ready`、`settings`、`help-ngs-samples`、`ngs-warming`、`ngs-running`、`results-ngs-all-ok`。

| 秒 | 畫面 | 鏡頭與標示 | 字幕（出處） |
| --- | --- | --- | --- |
| 0–3 | 標題卡 | NGS 分析流程／從 FASTQ 到每個樣本的物種清單 | — |
| 3–10 | `ngs-empty` | 全景框三個步驟 → 推近第一步 | 分析頁先填三個資料夾／資料庫、樣本、輸出（README「跑第一次分析」2）<br>先選 BLAST 資料庫資料夾／比對結果與學名都來自它（help `ngs-samples`） |
| 10–18 | `ngs-partial` | 框「使用的資料庫」→ 平移到紅色錯誤列 | 選好資料夾後／再挑要用的資料庫（README 操作步驟 2、3）<br>樣本要成對的 R1、R2／配不上對的會擋下分析（help `ngs-samples`、README 準備樣本檔） |
| 18–26 | `ngs-ready` | 框輸出資料夾警告 → 拉回全景框狀態列 → 游標點「?」 | 輸出資料夾裡上次的／步驟資料夾會被清除（help `ngs-samples`）<br>三項都通過後／狀態列顯示可以開始（README「跑第一次分析」3） |
| 26–30 | `help-ngs-samples` | 推近說明卡片，框連結 | 區塊標題旁的「?」／點開有說明與連結（README「跑第一次分析」末段） |
| 30–38 | `settings` | 框 Primer 組合 → 框整個對話框 | 預設組合是 MiFish-U／也可以自訂（help `ngs-primer`）<br>改過的參數不會存檔／關閉程式後回到預設（help `ngs-settings`） |
| 38–41 | `ngs-ready` | 游標點「開始分析」 | 出現「可以開始」後／按「開始分析」（README「跑第一次分析」3） |
| 41–49 | `ngs-warming` | 推近並框住蝦虎的說明泡泡 | 選好資料庫後／程式在背景先讀進記憶體（README 常見問題「第一次 BLAST…」）<br>沒讀完也能開始／只是 BLAST 那一步會久一點（同上） |
| 49–73 | `ngs-running` | 全景框進度卡 → 每兩步一組由左向右（品質單獨一組） | 分析分成九個步驟／進度列顯示目前是哪一步（README「操作步驟」執行中）<br>Primer：剪掉 Primer／合併：R1、R2 接成一條（help `ngs-flow` A、B）<br>品質：從第一個等於或／低於門檻的鹼基起截斷（C）<br>長度：只留達門檻的序列／去重：相同序列併成一筆（D、E）<br>ZOTU：去除定序錯誤與嵌合體／OTU 表：計算每條的讀數（F、G）<br>BLAST：與資料庫比對／整理：合併比對與讀數（H、I） |
| 73–80 | `results-ngs-all-ok` | 框整張表 → 推近表頭 | 跑完後自動切到「結果」／每個樣本一列（README「跑第一次分析」）<br>表格列出各樣本的讀數／與最多的物種（畫面欄位） |
| 80–85 | 片尾卡 | — | 下一支：結果判讀 |

與分鏡草稿的差異：不放 Log 面板的鏡頭（`log-open` 狀態的 Log 內容是示意用的假紀錄行）；Primer 與門檻改為「預設組合是 MiFish-U」＋「參數不存檔」（設定對話框的截圖看不到門檻欄位，門檻的說法放在流程的品質、長度兩步）；預讀只描述 README 寫的事實，不寫效果。

## 影片二：結果判讀（目標 70 秒，未做）

| # | 畫面狀態 | 鏡頭 | 字幕 |
| --- | --- | --- | --- |
| 1 | 標題卡 | — | 標題「結果判讀」；副標「每個樣本測到什麼、可信度如何」 |
| 2 | `results-ngs-all-ok` | 全景 → 推近上方摘要 | 上方是這一批的總結 / 樣本數、耗時、輸出位置 |
| 3 | `results-ngs-all-ok` | 推近表格的讀數與 ZOTU／物種欄 | 讀數是通過過濾的序列數 / ZOTU 是去噪後的序列型 |
| 4 | `results-ngs-all-ok` | 平移到主要物種欄 | 主要物種依讀數比例排列 |
| 5 | `results-ngs-all-ok` | 平移到 NO HIT 欄 | NO HIT 是資料庫裡 / 找不到相近序列的比例 |
| 6 | `results-ngs-partial` | 全景 → 框線強調失敗列 | 失敗的樣本直接寫出原因 / 其他樣本不受影響 |
| 7 | `results-ngs-partial` | 游標點失敗列 | 點失敗的樣本可以看 Log |
| 8 | 輸出表（由 3CH 真實輸出的 xlsx 轉成的表格畫面） | 推近欄位：Identity、Ratio、中文名、科 | 每個樣本一份 Excel / 含相似度、比例與中文名 |
| 9 | 同上 | 平移到中文名與有效名欄 | 中文名來自對照表 / 查不到的物種會留空 |
| 10 | 結尾卡 | — | 「下一支：建立與合併資料庫」 |

（欄位名稱與意義以結果頁實際表頭與 README「看結果」章節為準；字幕要逐句對照 README 與 `help_cards.py`，草稿字幕未對照過。輸出表的資料用
`C:\Users\Andy\AppData\Local\Temp\claude\s\045273519933\scratchpad\ngs_win_out\I_sorted_blasts\3CH_zh_added.xlsx` 的前十幾列，畫成與程式同色系的表格，標明「輸出的 Excel（示意）」；
該表格畫面不是 `ui_preview` 的狀態，要自己產生 PNG 放進 `shots/`，並在 `shots.txt` 註明產生方式。）

## 影片三：建立與合併資料庫（目標 85 秒，未做）

畫面狀態名稱以 `ui_preview.py --help` 為準（`db-empty`、`db-errors`、`db-ready`、`db-done`、`db-merge-ready`、`db-merge-done`、`help-db-*` 等）。

| # | 畫面 | 鏡頭 | 字幕 |
| --- | --- | --- | --- |
| 1 | 標題卡 | — | 標題「建立與合併資料庫」；副標「BLAST 要比對的參考序列」 |
| 2 | 資料庫頁（空白） | 全景 | 建庫需要三樣東西 |
| 3 | 同上 | 推近 FASTA 欄 | 一：參考序列的 FASTA / 標頭開頭是序列編號 |
| 4 | 同上 | 平移到 accession2taxid 欄 | 二：序列編號對應的物種 / NCBI 的 accession2taxid |
| 5 | 同上 | 平移到 taxdb 欄 | 三：物種的名稱資料 taxdb / BLAST 才印得出學名 |
| 6 | 檢查有錯的狀態 | 框線強調錯誤訊息 | 自己定序的序列沒有 accession / 程式會列出來並停下 |
| 7 | 檢查通過、顯示摘要 | 推近摘要裡的學名清單 | 用對照表指定它們的 taxid / 開始前先確認學名 |
| 8 | 執行中 → 完成 | 游標點「開始」，切到完成 | 建好的庫與紀錄檔 / 都在輸出資料夾 |
| 9 | 合併資料庫（已選兩個來源） | 分段控制切換，推近來源清單 | 臨時要加的序列另外建一個小庫 / 再和主庫合併 |
| 10 | 合併完成 | 推近結果 | 合併只產生一個別名檔 / 原本的庫不會被改動 |
| 11 | `ngs-ready`（資料庫選單） | 推近資料庫欄 | 在 NGS 頁選 Combined 開頭的名稱 |
| 12 | 結尾卡 | — | 「詳細說明見程式內的使用說明」 |

（字幕草稿尚未逐句對照 README「資料庫」章節與 `help_cards.py` 的 `db-*` 卡片；製作時逐句核對，對不上的改寫成不含具體宣稱的句子。）
