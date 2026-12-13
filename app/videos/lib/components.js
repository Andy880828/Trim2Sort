/* Trim2Sort 影片元件庫 (三支影片共用, 只做時間軸與 DOM 建構, 樣式在 theme.css)。
   所有時間都是整支影片的絕對秒數; 所有位置都是「截圖座標的比例」(0..1), 不寫螢幕像素。
   為了好量座標, 提供 T2S.P / T2S.R: 在「縮成 1200x720 的預覽圖」上量像素, 轉成比例。
   元件: card · shot (camera / start / cursor / box) · captions · P / R
   確定性: 不用 Date / random / rAF / CSS transition, 全部掛在同一條 gsap timeline。 */
(function () {
  const W = 1800, H = 1080, X0 = 60;           // world 尺寸與在畫面上的左邊界 (截圖 5:3 貼齊畫面高度)
  const REF_W = 1200, REF_H = 720;             // 量座標用的參考圖尺寸 (截圖縮成 1200 寬)
  const EASE = { enter: "expo.out", cam: "power2.inOut", exit: "power3.in", soft: "power2.out" };
  const el = (tag, cls, html) => { const e = document.createElement(tag); if (cls) e.className = cls; if (html != null) e.innerHTML = html; return e; };

  /* 座標換算: 在 1200x720 的預覽圖上量到的像素 -> 比例
     T2S.P(x, y) -> [fx, fy]            點
     T2S.R(x0, y0, x1, y1) -> {fx, fy, fw, fh}   矩形 (左上角與右下角), 可直接展開給 box: s.box({ at, ...T2S.R(...) }) */
  const P = (x, y) => [x / REF_W, y / REF_H];
  const R = (x0, y0, x1, y1) => ({ fx: x0 / REF_W, fy: y0 / REF_H, fw: (x1 - x0) / REF_W, fh: (y1 - y0) / REF_H });

  /* (a)(f) 標題卡 / 結尾卡
     T2S.card(tl, sceneEl, {t, dur, kicker, title, sub, first=false, fadeOut=true})
     進場: 各行錯開 0.12s, expo.out; 非 first 的卡整張 0.4s 淡入 (蓋在前一個場景上, 不經過黑底)。
     退場: 0.3s 淡出 (dur 的最後 0.3 秒); fadeOut:"text" 只淡出文字 (後面接截圖場景時用, dur 設成截圖開始淡入的時間);
     最後一張卡 fadeOut:false, 停在末幀。first:true 的卡第 0 幀就有內容 (縮圖用)。 */
  function card(tl, scene, o) {
    scene.classList.add("card");
    scene.append(el("div", "glow"));
    const col = el("div", "col");
    const parts = [];
    if (o.kicker) parts.push(el("div", "kicker", o.kicker));
    parts.push(el("div", "title", o.title));
    parts.push(el("div", "rule"));
    if (o.sub) parts.push(el("div", "sub", o.sub));
    parts.forEach((p) => col.append(p));
    scene.append(col);
    if (!o.first) tl.fromTo(scene, { opacity: 0 }, { opacity: 1, duration: 0.4, ease: EASE.soft }, o.t);
    parts.forEach((p, i) => {
      if (o.first) tl.fromTo(p, { scale: 1.06 }, { scale: 1, duration: 0.9, ease: EASE.enter }, o.t + i * 0.08);
      else tl.fromTo(p, { opacity: 0, y: 36 }, { opacity: 1, y: 0, duration: 0.6, ease: EASE.enter }, o.t + 0.1 + i * 0.12);
    });
    if (o.fadeOut !== false) {
      const end = o.t + o.dur;
      tl.to(col, { opacity: 0, duration: 0.3, ease: EASE.exit }, end - 0.3);
      // fadeOut:"text" 只淡出文字, 底圖留著讓下一個場景淡入蓋上來 (標題卡用; 一起淡出會露出底色閃一下)
      if (o.fadeOut !== "text") tl.to(scene.querySelector(".glow"), { opacity: 0, duration: 0.3, ease: EASE.exit }, end - 0.3);
    }
  }

  /* (b) 截圖場景: 整張淡入, 之後用 .camera() 推近/平移。回傳控制物件。
     T2S.shot(tl, sceneEl, {t, dur, src, fadeIn=0.4, fadeOut=0})
     銜接下一個場景: 下一個場景的 data-start = 本場景 t + 要停的時間, 本場景 dur 多留 0.4 秒讓下一個場景完全蓋上來
     (fadeOut 預設 0: 不淡出, 避免兩張都半透明時露出底色閃一下); z-index 後面的場景要比前面大。
     相機以「畫面中心要看的點 (fx,fy)」與 zoom 描述 (可用 screenX/screenY 偏移)。 */
  function shot(tl, scene, o) {
    scene.classList.add("shot");
    const world = el("div", "world");
    const img = el("img"); img.src = o.src; img.decoding = "sync";
    world.setAttribute("data-layout-allow-overflow", ""); // 相機放大時 world 本來就超出畫面
    world.append(img); scene.append(world);
    const fadeIn = o.fadeIn ?? 0.4, fadeOut = o.fadeOut ?? 0, end = o.t + o.dur;
    tl.set(world, { x: 0, y: 0, scale: 1 }, 0);
    tl.fromTo(scene, { opacity: 0 }, { opacity: 1, duration: fadeIn, ease: EASE.soft }, o.t);
    if (fadeOut > 0) tl.to(scene, { opacity: 0, duration: fadeOut, ease: EASE.exit }, end - fadeOut);

    // 相機姿態: 要看的點移到畫面中心; zoom>1 時夾住, 不露出截圖邊界 (截圖外是底色, 露邊像出錯)
    const pose = (c) => {
      const z = c.zoom ?? 1, cx = 960 + (c.screenX ?? 0), cy = 540 + (c.screenY ?? 0);
      let x = cx - X0 - z * c.fx * W, y = cy - z * c.fy * H;
      if (z > 1) { x = Math.min(-X0, Math.max(1920 - X0 - z * W, x)); y = Math.min(0, Math.max(1080 - z * H, y)); }
      else { x = 0; y = 0; }
      return { x, y, scale: z };
    };

    const api = { world };
    /* 鏡頭: at 秒開始, 用 dur 秒 (預設 1.1) 移到 (fx,fy)、放大 zoom 倍。power2.inOut */
    api.camera = (at, c) => { tl.to(world, { ...pose(c), duration: c.dur ?? 1.1, ease: EASE.cam }, at); };
    /* 場景一開始的鏡頭 (不用動畫): 接在前一個場景的鏡頭後面時, 填同樣的 fx/fy/zoom, 溶接時畫面不跳 */
    api.start = (c) => { tl.set(world, pose(c), o.t); };

    /* (c) 游標: s.cursor({at, from:[fx,fy], to:[fx,fy], dur=1.0, zoom, click})
       zoom = 游標移動期間的相機倍率 (用 1/zoom 縮放使畫面上大小固定, 要與當時的鏡頭一致)。
       click: 到達後停頓幾秒再按 (讓觀眾先看到目標), 按下縮 88% 回彈 + 漣漪; 不給就不按。
       游標淡入 0.25s; 點擊後 0.7s 淡出。 */
    api.cursor = (c) => {
      const z = c.zoom ?? 1, s = 1 / z;
      const cur = el("div", "cursor",
        '<svg viewBox="0 0 44 44" width="44" height="44"><path d="M4 2 L4 33 L12 26 L18 40 L24 37 L18 24 L29 24 Z" fill="#fff" stroke="#0D0E11" stroke-width="2.5" stroke-linejoin="round"/></svg>');
      world.append(cur);
      const p0 = [c.from[0] * W, c.from[1] * H], p1 = [c.to[0] * W, c.to[1] * H];
      tl.set(cur, { x: p0[0], y: p0[1], scale: s, opacity: 0 }, 0);
      tl.to(cur, { opacity: 1, duration: 0.25, ease: EASE.soft }, c.at);
      tl.to(cur, { x: p1[0], y: p1[1], duration: c.dur ?? 1.0, ease: EASE.cam }, c.at);
      if (c.click != null) {
        const t = c.at + (c.dur ?? 1.0) + c.click;
        tl.to(cur, { scale: s * 0.88, duration: 0.09, ease: "power2.in" }, t);
        tl.to(cur, { scale: s, duration: 0.25, ease: "power3.out" }, t + 0.09);
        const rp = el("div", "ripple"); rp.style.left = p1[0] + "px"; rp.style.top = p1[1] + "px";
        world.append(rp);
        tl.set(rp, { scale: 0.2 * s, opacity: 0 }, 0);
        tl.fromTo(rp, { scale: 0.2 * s, opacity: 0.95 }, { scale: 1.6 * s, opacity: 0, duration: 0.7, ease: EASE.soft }, t);
        tl.to(cur, { opacity: 0, duration: 0.3, ease: EASE.exit }, t + 0.7);
      }
    };

    /* (d) 框線強調: s.box({at, fx, fy, fw, fh, until})  (fx,fy = 左上角比例, fw,fh = 寬高比例; 通常用 ...T2S.R(...))
       0.5s 畫出外框, 內部淡黃光淡入; until 秒淡出 (0.25s), 不給就留到場景結束。 */
    api.box = (b) => {
      const pad = 10, x = b.fx * W - pad, y = b.fy * H - pad, w = b.fw * W + 2 * pad, h = b.fh * H + 2 * pad;
      const NS = "http://www.w3.org/2000/svg";
      const svg = document.createElementNS(NS, "svg");
      svg.setAttribute("class", "box");
      svg.setAttribute("width", w); svg.setAttribute("height", h);
      svg.setAttribute("viewBox", `0 0 ${w} ${h}`);
      svg.style.left = x + "px"; svg.style.top = y + "px";
      const fill = document.createElementNS(NS, "rect"); fill.setAttribute("class", "fillglow");
      const r = document.createElementNS(NS, "rect");
      [fill, r].forEach((q) => { q.setAttribute("x", 2.5); q.setAttribute("y", 2.5); q.setAttribute("width", w - 5); q.setAttribute("height", h - 5); q.setAttribute("rx", 14); });
      r.setAttribute("pathLength", 1); r.style.strokeDasharray = 1; r.style.strokeDashoffset = 1;
      svg.append(fill, r); world.append(svg);
      tl.set(svg, { opacity: 0 }, 0); tl.set(fill, { opacity: 0 }, 0);
      tl.set(svg, { opacity: 1 }, b.at);
      tl.to(r, { strokeDashoffset: 0, duration: 0.5, ease: EASE.enter }, b.at);
      tl.to(fill, { opacity: 1, duration: 0.4, ease: EASE.soft }, b.at + 0.2);
      if (b.until != null) tl.to(svg, { opacity: 0, duration: 0.25, ease: EASE.exit }, b.until);
    };
    return api;
  }

  /* (e) 字幕: T2S.captions(tl, layerEl, [{at, dur, text, top}], layerTopEl?)  text 用 \n 分行; top:true 的字幕放畫面上方 (離上緣 96px), 要另給一個 layerTopEl
     (獨立的 section; 試過把上方字幕放在下方字幕層裡用負的 top 定位, 在 HyperFrames 算圖時整則消失, 原因沒查出來)。
     規範 (建構時檢查, 違反就丟錯讓 check 失敗): 每行 <= 16 字、<= 2 行、不以逗號句號結尾、
     一次只顯示一組、每則 >= 3 秒、不可從 0 秒開始。進場 0.25s, 退場 0.12s 淡出後用 tl.set 硬關閉。 */
  function captions(tl, layer, items, layerTop) {
    layer.classList.add("captions");
    if (layerTop) layerTop.classList.add("captions", "at-top");
    let prevEnd = 0;
    items.forEach((c, i) => {
      const lines = c.text.split("\n");
      if (lines.length > 2) throw new Error(`字幕 #${i} 超過兩行: ${c.text}`);
      lines.forEach((l) => { if ([...l].length > 16) throw new Error(`字幕 #${i} 單行超過 16 字 (${[...l].length}): ${l}`); });
      if (/[，。、,.！!？?：；]$/.test(c.text)) throw new Error(`字幕 #${i} 不可以標點結尾: ${c.text}`);
      if (c.at < 0.1) throw new Error(`字幕 #${i} 不可從 0 秒開始`);
      if (c.at < prevEnd) throw new Error(`字幕 #${i} 與前一則重疊`);
      if (c.dur < 3) throw new Error(`字幕 #${i} 太短 (<3s): ${c.text}`);
      prevEnd = c.at + c.dur;
      const e = el("div", "cap", `<span>${lines.join("<br>")}</span>`);
      if (c.top && !layerTop) throw new Error(`字幕 #${i} 要放上方但沒有給 layerTop`);
      (c.top ? layerTop : layer).append(e);
      tl.set(e, { opacity: 0, visibility: "hidden" }, 0);
      tl.set(e, { visibility: "visible" }, c.at);
      tl.fromTo(e, { opacity: 0, y: 14 }, { opacity: 1, y: 0, duration: 0.25, ease: EASE.enter }, c.at);
      tl.to(e, { opacity: 0, duration: 0.12, ease: EASE.exit }, c.at + c.dur - 0.12);
      tl.set(e, { visibility: "hidden" }, c.at + c.dur);
    });
  }

  window.T2S = { card, shot, captions, P, R, EASE };
})();
