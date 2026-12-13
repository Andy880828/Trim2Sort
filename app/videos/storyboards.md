# Trim2Sort 示範影片（三支）

共同規格：1920×1080、30 fps、無旁白、程式合成的背景音樂、繁體中文字幕（每行 ≤16 字、最多兩行、不以標點結尾、每則 ≥3 秒）、深色、
以程式的畫面截圖加鏡頭動作為主。截圖是 `ui_preview.py` 的示意資料畫面，不是真的在跑。
用字精簡專業，不用驚嘆號與口號，中文介面用「Primer」。字幕的每一句都要能在 `app/src/ui/help_cards.py` 或根目錄 `README.md` 找到出處；不寫沒量過的效果。
片頭卡約 3 秒、片尾卡約 4 秒；片尾卡指向下一支。

## 製作方式

需要 Node.js 22 以上與 FFmpeg（已在 PATH）。以下指令都在 `app/videos/` 底下（截圖那一行在 `app/`）。
```
npm install                                             # 取得 GSAP 並複製成 lib/gsap.min.js（不進 git；GSAP 授權為 standard no-charge，不提交檔案）
(在 app/) 依 shots.txt 重新產生截圖（PowerShell）:  $env:QT_SCALE_FACTOR='4'; Get-Content videos\shots.txt -Encoding UTF8 | Where-Object { $_ -and -not $_.StartsWith('#') } | ForEach-Object { $v,$s = $_ -split ' '; uv run python scripts/ui_preview.py --state $s --lang zh --size 900x540 --out videos\$v\shots | Out-Null; Move-Item -Force videos\$v\shots\${s}_zh_900x540.png videos\$v\shots\$s.png }
node run.mjs 01-ngs-flow check                          # lint + 版面 + 時間軸檢查，零 error 才 render
node run.mjs 01-ngs-flow render                         # 輸出 out/01-ngs-flow.mp4（約 1 分鐘，無聲）；snapshot --at 5,12 可只抽指定秒數的 PNG
node music.mjs 01-ngs-flow                              # 合成配樂並混進 out/01-ngs-flow.mp4（畫面不重新編碼）；後面加一個音樂檔路徑就改用自己的音樂
```
`run.mjs` 是唯一入口：固定 `hyperframes@0.10.39`、關閉遙測、只放行 check／lint／preview／render／snapshot（沒有 share、publish）。
它把 `lib/` 與該影片資料夾複製到 `.stage/<影片>/` 再執行，因為 HyperFrames 以 composition 所在資料夾為專案根，不能用 `../lib`。
配樂在 render 之後才加（`music.mjs`）：84 BPM 的四和弦循環，和弦墊底、分解和弦、低音三層，三支影片同一個動機、不同的調；音量調到 -22 LUFS，頭尾淡入淡出。
重新 render 會得到無聲的檔案，要再執行一次 `music.mjs`。旋律、速度、音量都是該檔開頭的常數。
截圖用 `QT_SCALE_FACTOR=4` 配 900×540 視窗，得到 3600×2160（5:3），影片裡以 1800×1080 擺放，推近 2 倍仍是原生解析度。

## 元件與慣例（範例見 `01-ngs-flow/index.html`）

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

## 影片一：NGS 分析流程（91.1 秒，已完成；第 10.5 包依新介面重截重算）

截圖狀態：`ngs-empty`、`ngs-partial`、`ngs-ready`、`settings`、`settings-custom`、`help-ngs-samples`、`ngs-warming`、`ngs-running`、`results-ngs-all-ok`。

| 秒 | 畫面 | 鏡頭與標示 | 字幕（出處） |
| --- | --- | --- | --- |
| 0–3 | 標題卡 | NGS 分析流程／從 FASTQ 到每個樣本的物種清單 | — |
| 3–10 | `ngs-empty` | 全景框三個步驟 → 推近第一步 | 分析頁先填三個資料夾／資料庫、樣本、輸出（README「跑第一次分析」2）<br>先選 BLAST 資料庫資料夾／比對結果與學名都來自它（help `ngs-samples`） |
| 10–18 | `ngs-partial` | 框「使用的資料庫」→ 平移到紅色錯誤列 | 選好資料夾後／再挑要用的資料庫（README 操作步驟 2、3）<br>樣本要成對的 R1、R2／配不上對的會擋下分析（help `ngs-samples`、README 準備樣本檔） |
| 18–26 | `ngs-ready` | 框輸出資料夾警告 → 拉回全景框狀態列 → 游標點「?」 | 輸出資料夾裡上次的／步驟資料夾會被清除（help `ngs-samples`）<br>三項都通過後／狀態列顯示可以開始（README「跑第一次分析」3） |
| 26–30 | `help-ngs-samples` | 推近說明卡片，框連結 | 區塊標題旁的「?」／點開有說明與連結（README「跑第一次分析」末段） |
| 30–33.6 | `settings` | 框 Primer 組合 | 預設組合是 MiFish-U／也可以自訂（help `ngs-primer`） |
| 33.6–43.7 | `settings-custom` | 框組合與名稱 → 框正向 Primer → 拉遠框整個對話框 | 自訂的 Primer 可以命名／按「確定」後存成組合（help `ngs-primer`；README「自訂 Primer」）<br>正反向都填訂購或文獻／上的 5'→3' 序列（help `ngs-primer`）<br>門檻與工具路徑不會存檔／關閉程式後回到預設（help `ngs-settings`；README「調整參數」） |
| 43.7–47.5 | `ngs-ready` | 游標點「開始分析」 | 出現「可以開始」後／按「開始分析」（README「跑第一次分析」3） |
| 47.5–55.1 | `ngs-warming` | 推近並框住蝦虎的說明泡泡 | 選好資料庫後／程式在背景先讀進記憶體（README 常見問題「第一次 BLAST…」）<br>沒讀完也能開始／只是 BLAST 那一步會久一點（同上） |
| 55.1–78.9 | `ngs-running` | 全景框進度卡 → 每兩步一組由左向右（品質單獨一組） | 分析分成九個步驟／進度列顯示目前是哪一步（README「操作步驟」執行中）<br>Primer：剪掉 Primer／合併：R1、R2 接成一條（help `ngs-flow` A、B）<br>品質：從第一個等於或／低於門檻的鹼基起截斷（C）<br>長度：只留達門檻的序列／去重：相同序列併成一筆（D、E）<br>ZOTU：去除定序錯誤與嵌合體／OTU 表：計算每條的讀數（F、G）<br>BLAST：與資料庫比對／整理：合併比對與讀數（H、I） |
| 78.9–86.7 | `results-ngs-all-ok` | 框整張表 → 推近表頭 | 跑完後自動切到「結果」／每個樣本一列（README「跑第一次分析」）<br>表格列出各樣本的讀數／與最多的物種（畫面欄位） |
| 86.7–91.1 | 片尾卡 | — | 下一支：結果判讀 |

與分鏡草稿的差異：不放 Log 面板的鏡頭（`log-open` 狀態的 Log 內容是示意用的假紀錄行）；Primer 改為「預設組合是 MiFish-U」＋「自訂組合可命名存檔、照 5'→3' 填」＋「門檻與工具路徑不存檔」（設定對話框在 900×540 視窗只露出組合、名稱與正向 Primer，看不到門檻欄位，門檻的說法放在流程的品質、長度兩步）；預讀只描述 README 寫的事實，不寫效果。

第 10.5 包的改動：舊字幕「改過的參數不會存檔／關閉程式後回到預設」已不對（程式會記住上次選的 Primer 組合），改成「門檻與工具路徑不會存檔」；新增 `settings-custom` 一幕與兩則字幕（自訂組合命名存檔、5'→3'）；其餘各幕的鏡頭與框線座標對新截圖重量後無變動（分析頁、進度頁、結果頁版面與舊版相同），後段整體順延 6.1 秒。

## 影片二：結果判讀（80.8 秒，已完成；第 10.5 包重截重算）

截圖狀態：`results-ngs-all-ok`、`help-results-ngs-table`、`results-ngs-partial`；第 4 幕是 `index.html` 內以 HTML 畫的輸出表（資料取自 3CH 樣本現行對照表實跑的 `3CH_zh_added.xlsx`，不是 `ui_preview` 狀態，`shots.txt` 無對應行）。

| 秒 | 畫面 | 鏡頭與標示 | 字幕（出處） |
| --- | --- | --- | --- |
| 0–3 | 標題卡 | 結果判讀／結果頁與結果檔的每一欄 | — |
| 3–10 | `results-ngs-all-ok` | 框摘要列 → 框整張表 | 上方列出樣本數／與各狀態的數目（畫面）<br>每列是一個樣本／欄位由左向右依序看（help `results-ngs-table`） |
| 10–22 | 同上 | 推近讀數欄 → OTU／物種欄（框住前五列） | 讀數是結果檔 Reads 欄／的總和（help `results-ngs-table`）<br>OTU 是不重複的／ZOTU 數（同）<br>物種是代表列的不同學名數／不含 N/A（同） |
| 22–31 | 同上 | 推近最多的物種欄 → NO HIT 欄 | 百分比的分母／是該樣本的總讀數（同）<br>NO HIT 是 BLAST／沒有任何比對的讀數比例（同；README「結果頁的數字」） |
| 31–36 | `help-results-ngs-table` | 推近並框住說明卡片（上方字幕） | 說明卡片寫了這些算法／「—」代表沒有算，不是 0（同） |
| 36–44 | `results-ngs-partial` | 框失敗與沒有結果兩列 → 推近並框列尾按鈕 | 失敗與沒有結果的樣本／直接寫出原因（README「看結果」表、畫面）<br>失敗列的按鈕是「看 Log」／其餘樣本照常列出（README「看結果」；`results_view.action_of`、`action_text`） |
| 44–76.4 | 輸出表（HTML） | 表頭 → Identity 欄 → Ratio 欄 → 第一列 → *DUPE* 列 → *FILTERED* 列 → *NO HIT* 列 → 中文名與科（三列）→ Oreochromis sp. 與 Homo sapiens 的空白儲存格；以黃色底色標示 | 每個樣本一個 xlsx／有中文名對照表時另有中文名版本（help `results-ngs-file`）<br>Identity 是與資料庫序列／的相似度（同）<br>Ratio 是佔總讀數的比例／Zotu1 是 0.105613（同；數值取自 xlsx）<br>Stat 空白為代表列／Identity 達 97%（同）<br>\*DUPE\* 是另一物種／也達 97%，兩者無法區分（同）<br>未達 97% 的是／\*FILTERED\*（同）<br>沒有任何比對的是／\*NO HIT\*（同）<br>物種在中文名對照表裡／就帶出中文名與科（help `ngs-settings`）<br>不在表裡由屬名補科／屬也查不到就全部空白（同） |
| 76.4–80.8 | 片尾卡 | 下一支：建立與合併資料庫／BLAST 要比對的參考序列 | — |

輸出表：標題「3CH 樣本的結果檔（節錄）」，右側註明「3CH_zh_added.xlsx 的 11 欄、9 列；Ratio 顯示到小數 6 位」。取 xlsx 的前 11 欄（OTU 至 Scientific_name_cn；略 Valid_name、Habitat、Distribution），資料列序號（不含表頭、從 0 起）0、1、2、8–12、68，其間以 ⋮ 表示略過。Ratio 在 xlsx 存完整精度（如 0.1056130491398807），畫面四捨五入顯示。

第 10.5 包的改動：三張截圖重截（結果頁版面無變動；`results-ngs-partial` 多了「補充表套用 3 筆」與共同後綴一行，框線仍對得上），兩則字幕的「對照表」改寫成畫面上的「中文名對照表」；輸出表（HTML）未動。

與草稿的差異：不放「點失敗的樣本看 Log」的點擊（`log-open` 的 Log 內容是示意用的假紀錄行，且程式的失敗列操作是列尾「看 Log」鈕／雙擊／Enter，只框出按鈕）；讀數、OTU、物種、NO HIT 的說法改以 `results-ngs-table` 卡片為準；沒有「主要物種依讀數比例排列」「可信度」之類草稿字幕；片頭副標改為中性描述；不說任何數字算好或不好。

## 影片三：建立與合併資料庫（98.5 秒，已完成；第 10.5 包依新資料庫頁重排前半）

截圖狀態：`db-empty`、`db-unmapped`、`db-own-open`、`db-ready-table`、`db-ready-own`、`db-running`、`db-done`、`db-merge-empty`、`db-merge-ready`、`db-merge-done`。

| 秒 | 畫面 | 鏡頭與標示 | 字幕（出處） |
| --- | --- | --- | --- |
| 0–3 | 標題卡 | 建立與合併資料庫／BLAST 要比對的參考序列 | — |
| 3–17.4 | `db-empty` | 框 FASTA、accession2taxid、taxdb 三格 → 推近依序框 FASTA、accession2taxid、taxdb | 建庫要準備的檔案／程式不下載也不挑序列（README「資料庫」開頭）<br>序列 FASTA 的標頭／以 accession 開頭（help `db-sequences`）<br>accession2taxid／用來查每條序列的 taxid（同上）<br>taxdb：BLAST 用它／把 taxid 轉成學名（help `db-taxdb`） |
| 17.4–25.2 | `db-unmapped` | 框 FASTA 格的錯誤區 → 推近框未對應的序列清單（第二則字幕放上方） | 自己定序的序列／沒有 accession（help `db-own-sequences`）<br>查不到 taxid 的序列／會全部列出並拒絕建庫（help `db-sequences`、README「建立資料庫」末段） |
| 25.2–36.6 | `db-own-open` | 框展開的說明與序列對照表格 → 框序列對照表列 → 推近框右側「範例檔」連結 | 點開「有自己定序的序列」／用序列對照表指定 taxid（help `db-own-sequences`；README「自己定序的序列」）<br>序列對照表兩欄／序列編號與 taxid（同上）<br>「範例檔」開啟範例資料夾／可對照各檔要填的格式（help `db-sequences`；README「範例檔」） |
| 36.6–44.3 | `db-ready-table` | 推近框反查學名欄 → 框序列對照表整格（字幕放上方） | 欄位下方列出反查的學名／請逐筆核對（help `db-own-sequences`；README「自己定序的序列」）<br>taxdb 查不到、編號重複／或不在 FASTA 都會被擋下（README「自己定序的序列」第三點） |
| 44.3–55.5 | `db-ready-own` | 框名稱與輸出資料夾 → 推近框「將要做什麼」→ 游標點「開始建庫」 | 名稱用英數字、底線、連字號／輸出資料夾路徑不能有中文（help `db-output`）<br>開始前先列出將要做什麼／序列數、taxid 數與磁碟空間（help `db-plan`）<br>確認後再按／「開始建庫」（README 建立步驟 3） |
| 55.5–66.3 | `db-running` | 框步驟列 → 框第 1 步 → 框第 2–4 步 | 建庫分四個步驟／進度列顯示目前是哪一步（help `db-build-flow`）<br>1 對應 taxid：寫成／makeblastdb 的對照表（同上 1）<br>整理標頭後建庫／再放進輸出資料夾（同上 2–4） |
| 66.3–70.8 | `db-done` | 框結果表與三個按鈕 | 完成後列出序列數與紀錄檔／可以直接開啟輸出資料夾（README 建立步驟 5） |
| 70.8–75.1 | `db-merge-empty` | 框「合併資料庫」分頁 → 框來源列 | 臨時要加的序列／先建小庫，再與主庫合併（README「合併資料庫」） |
| 75.1–83.0 | `db-merge-ready` | 框「將要做什麼」→ 框「要複製到輸出資料夾」列 | 「將要做什麼」會寫出／要複製的檔案與容量（help `db-plan`）<br>不在輸出資料夾的來源／會整個複製進來（help `db-merge-sources`、`db-merge-flow`） |
| 83.0–94.1 | `db-merge-done` | 框結果表 → 推近框底部提示列 | 合併不重建，來源不改動／只產生 .nal 別名檔與紀錄檔（help `db-merge-sources`）<br>在 NGS 頁選這個資料夾（README「合併資料庫」末段）<br>資料庫選單會出現／「(Combined) 名稱」（同上；`db-merge-done` 提示列） |
| 94.1–98.5 | 片尾卡 | 說明在各區塊標題旁的「?」／點開有說明與連結 | — |

第 10.5 包的改動：資料庫頁改成預設只顯示 FASTA 與 accession2taxid 兩格，所以前半重排為「要準備什麼 → 自己定序的序列查不到 taxid → 點開連結用序列對照表指定、範例檔 → 反查學名」；新增 `db-own-open` 一幕；舊字幕「三樣都要自己準備」改為「建庫要準備的檔案／程式不下載也不挑序列」（accession2taxid 在序列全是自己定序時可不選，不能寫成三樣都必備）；「自己加的序列」改成「自己定序的序列」（與畫面一致）；步驟 1 的字幕改依 `db-build-flow` 第 1 步寫；片尾卡的「需要時隨時查看說明」改成有資訊的句子。`db-unmapped`、`db-ready-table`、`db-ready-own` 的捲動位置與舊版不同，座標全部重量。

與分鏡草稿的差異：不放 `ngs-ready`（其資料庫欄示意值為「(Combined) 12S_fish_v3」、資料夾 D:\eDNA_Data\db\12S，與合併完成畫面的 Mix_12S_v2 不同，改用 `db-merge-done` 底部提示列）；不放說明卡片截圖（節省時間，字幕出處仍引用卡片）；未講「多重 taxid 報告」（`db-done` 畫面有此列，卡片與 README 建立步驟無對應說明）；字幕不寫具體名稱，只寫「(Combined) 名稱」；示意資料的前後不一致：`db-unmapped` 與 `db-ready-table` 說 7 條序列由序列對照表指定，`db-ready-own` 的「將要做什麼」卻是「accession2taxid 32 條」，影片三不講數字，避免誤導；片尾卡不指向下一支。
