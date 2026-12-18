/* 報廢（減損）批次登錄（書籤小程式原始碼）
   用 build.py 壓成一行 javascript: 書籤。和「財產／物品移動」書籤是分開的工具，面板、暫存資料都不共用。
   寫法限制：只能用這種區塊註解、每個敘述都要有分號（壓成一行後不能靠換行）。
   流程：貼上「報廢需求單比對」程式「複製登錄清單」的內容（或自己打「編號 分號」）→ 在減損異動單明細按「新增」→
   每批：選編號（請選擇）→ 分號起訖（補 0 到 7 碼）→ 搜尋 → 勾這批 → 設定異動資料（選處理方式）→ 確定。
   設定後核取方塊消失＝已暫存，所以「符合但沒有核取方塊」的列當成之前已設定，不重做。
   下一步、完成由使用者自己按。做完按「複製結果」，貼回比對程式的「貼上登錄結果…」。
   偵察結果（物品減損頁，2026-12-15）：新增視窗「批次勾選異動資料／確認異動」和移動單相同
   （「物品編號/物品名稱」請選擇、master.ppCodeSemStart/End、更多條件、清除、搜尋、已建立 N 筆異動明細、thCheck0／check0..、設定異動資料、下一步）；
   設定視窗「輸入批次異動設定」：一個下拉「*處理方式」、異動類別／減損原因只顯示、master.sellAmount 唯讀、關閉／確定。
   選編號、勾選、每頁筆數、下拉的程式是從移動書籤（web-interact/fill.js）複製來的，那邊修了錯這裡也要跟著改。
   勾不上的列不停下來：記在 g.unchecked、跳過（多半已經處理過），結果輸出「待確認」；比對程式也標成無法登錄，使用者到系統確認後，已經處理過的用「抽除此頁」移除。
   測試：mock_scrap.html?autotest=1（&src=min、&kind=goods、&hiddencb=1、&manual=1、&wrongkind=1、&codemode=sel、&stuck=000002,000005）、?autotest=2 */
(function () {
  var W = window, D = document, PID = 'pscrap-panel', BKEY = 'pscrap-batch';
  var S = W.__pscrap = W.__pscrap || {};

  /* ---------- 比對規則（和移動書籤、工具相同） ---------- */
  function norm(s) { return String(s == null ? '' : s).normalize('NFKC').replace(/\s+/g, '').replace(/台/g, '臺'); }
  /* 編號：大小寫不分（物品編號可能以英文字母結尾，例如 501030101B，和 501030101A 是不同件） */
  function codeKey(s) { return norm(s).replace(/[‐‑‒–—―－﹣−_~～ー]/g, '-').toUpperCase(); }
  function subKey(s) { var k = codeKey(s); return /^\d+$/.test(k) ? (k.replace(/^0+/, '') || '0') : k; }
  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function arr(list) { return Array.prototype.slice.call(list); }
  function tx(s, n) { return String(s || '').replace(/\s+/g, ' ').trim().slice(0, n || 40); }
  function num(s) { var m = norm(s).match(/\d+/); return m ? +m[0] : 0; }
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  async function waitFor(fn, ms, step) {
    var t0 = Date.now();
    while (Date.now() - t0 < (ms || 5000)) { var v = fn(); if (v) { return v; } await sleep(step || 150); }
    return null;
  }
  function fatal(msg) { var e = new Error(msg); e.fatal = true; return e; }

  /* ---------- 搜尋結果表格：標題有「財產編號…」或「物品編號…」和「分號」，而且資料列有核取方塊 ---------- */
  function visible(el) { return !!(el.offsetWidth || el.offsetHeight || el.getClientRects().length); }
  function headers(tb) {
    var tr = tb.querySelector('thead tr') || tb.querySelector('tr');
    return tr ? arr(tr.children).map(function (c) { return norm(c.innerText); }) : [];
  }
  function findTable() {
    var found = null;
    arr(D.querySelectorAll('table')).forEach(function (tb) {
      if (!visible(tb) || P.contains(tb) || !tb.querySelector('tbody tr')) { return; }
      var h = headers(tb), ci = -1;
      h.forEach(function (t, i) { if (ci < 0 && /(財產|物品)編號/.test(t)) { ci = i; } });
      if (ci < 0) { h.forEach(function (t, i) { if (ci < 0 && t.indexOf('編號') >= 0 && t !== '編號') { ci = i; } }); }
      var si = h.indexOf('分號');
      /* 只認新增視窗裡的結果表格（主畫面的明細表格沒有核取方塊、也不在跳出視窗裡） */
      if (ci >= 0 && si >= 0 && (tb.closest(MODAL) || tb.querySelector('input[type=checkbox]'))) {
        found = { tb: tb, ci: ci, si: si, kind: /物品/.test(h[ci]) ? '物品' : /財產/.test(h[ci]) ? '財產' : '' };
      }
    });
    return found;
  }
  function nextPageEnabled(root) {
    var b = arr((root || D).querySelectorAll('button')).filter(function (x) { return visible(x) && norm(x.innerText) === '下一頁'; })[0];
    return !!(b && !b.disabled && b.getAttribute('aria-disabled') !== 'true');
  }
  /* 頁碼列「第 _ / N 頁，每頁 _ 筆」的 N（找不到回傳 0） */
  function pageCount(root) {
    var n = 0;
    arr((root || D).querySelectorAll('div,span,p,td,label')).forEach(function (e) {
      if (n || !visible(e) || P.contains(e)) { return; }
      var t = e.innerText || '';
      if (t.length > 80) { return; }
      var m = t.match(/\/\s*(\d+)\s*頁/);
      if (m) { n = +m[1]; }
    });
    return n;
  }
  function morePages(root) { return nextPageEnabled(root) || pageCount(root) > 1; }
  function tableScope(T) { return (T && (T.tb.closest('[role=dialog]') || T.tb.closest(MODAL))) || D; }
  function paint(tr, color) {
    tr.style.outline = '3px solid ' + color;
    arr(tr.children).forEach(function (td) { td.style.backgroundColor = color; });
  }
  function rowKey(tr, T) {
    var td = tr.children;
    if (td.length <= Math.max(T.ci, T.si)) { return ''; }
    return codeKey(String(td[T.ci].innerText).split('/')[0]) + '|' + subKey(td[T.si].innerText);
  }
  /* 重新找第 idx 列的核取方塊（React 重畫後 DOM 可能換掉）；該列的內容不是 key 時改用 key 找 */
  function rowCheckbox(idx, key) {
    var T = findTable();
    if (!T) { return null; }
    var rows = arr(T.tb.querySelectorAll('tbody tr')), tr = rows[idx];
    if (!tr || rowKey(tr, T) !== key) { tr = rows.filter(function (r) { return rowKey(r, T) === key; })[0]; }
    return tr ? tr.querySelector('input[type=checkbox]') : null;
  }
  /* 把一列的核取方塊設成 want，等它真的變了（系統連續快速點擊只記得最後一次，所以一筆一筆等） */
  async function setBox(t, want) {
    var cb = rowCheckbox(t.idx, t.key);
    if (!cb || cb.checked === want) { return false; }
    cb.click();
    await waitFor(function () { var c = rowCheckbox(t.idx, t.key); return c && c.checked === want; }, 1500, 30);
    await sleep(40);
    return true;
  }

  /* ---------- 系統畫面元素 ---------- */
  function buttons(root, text) {
    return arr((root || D).querySelectorAll('button')).filter(function (b) {
      return visible(b) && !P.contains(b) && norm(b.innerText) === norm(text);
    });
  }
  function prevLabel(e) {
    for (var a = e, i = 0; i < 4 && a; i++, a = a.parentElement) {
      var pv = a.previousElementSibling;
      if (pv && visible(pv) && norm(pv.innerText)) { return norm(pv.innerText).replace(/^\*/, ''); }
    }
    return '';
  }
  function setValue(inp, v) {
    var proto = inp.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
    Object.getOwnPropertyDescriptor(proto, 'value').set.call(inp, v);
    inp.dispatchEvent(new Event('input', { bubbles: true }));
    inp.dispatchEvent(new Event('change', { bubbles: true }));
  }
  var MODAL = '[role=dialog],[role=presentation],.MuiDialog-root,.MuiModal-root,.MuiDrawer-root';
  /* 新增視窗：有「更多條件／較少條件」按鈕（或分號起訖欄）的跳出視窗，裡面要有「搜尋」 */
  function addDialog() {
    var start = arr(D.querySelectorAll('button')).filter(function (b) {
      return visible(b) && !P.contains(b) && /^(更多條件|較少條件)$/.test(norm(b.innerText)) && b.closest(MODAL);
    })[0];
    if (!start) { start = arr(D.querySelectorAll('input[name$="CodeSemStart"]')).filter(function (e) { return visible(e) && e.closest(MODAL); })[0]; }
    if (!start) { return null; }
    var box = start.closest('[role=dialog]') || start.closest(MODAL);
    return buttons(box, '搜尋').length ? box : null;
  }
  /* 「物品編號/物品名稱」（或財產）旁的「請選擇」。標籤正規式要錨定整段，並排除關閉鈕（避免誤按 × 關掉新增視窗） */
  var CODE_LABEL = /^[^/]{0,6}編號\/[^/]{0,6}名稱$/;
  function picker(root) {
    return arr(root.querySelectorAll('button')).filter(function (b) {
      if (!visible(b) || /close/i.test(b.getAttribute('aria-label') || '') || /^[×✕xX]$/.test(norm(b.innerText))) { return false; }
      return CODE_LABEL.test(prevLabel(b));
    })[0];
  }
  function keywordInput() {
    return arr(D.querySelectorAll('input')).filter(function (e) {
      if (!visible(e) || P.contains(e) || /^(checkbox|radio|hidden)$/i.test(e.type)) { return false; }
      return /(keyword|queryStr|searchText)$/i.test(e.getAttribute('name') || '') || /關鍵字/.test(prevLabel(e));
    })[0];
  }
  function popupOf(inp) {
    for (var a = inp; a && a !== D.body; a = a.parentElement) { if (buttons(a, '確定').length) { return a; } }
    return null;
  }
  function enabled(b) { return !b.disabled && b.getAttribute('aria-disabled') !== 'true' && !/Mui-disabled/.test(b.className || ''); }
  /* 選編號視窗的穿梭框：中間沒有文字的箭頭按鈕；左邊標題含「可選／待選」，右邊＝已選 */
  function panels(pop) {
    var arrows = arr(pop.querySelectorAll('button')).filter(function (b) {
      return visible(b) && !norm(b.innerText) && !/close/i.test(b.getAttribute('aria-label') || '');
    });
    for (var a = arrows[0], i = 0; a && a !== pop && i < 6; i++, a = a.parentElement) {
      var pv = a.previousElementSibling, nx = a.nextElementSibling;
      if (pv && nx && /待選|可選/.test(pv.innerText || '')) { return { left: pv, right: nx, arrows: arrows }; }
    }
    return null;
  }
  function itemsIn(box, key, kf) {
    var c = arr(box.querySelectorAll('*')).filter(function (e) {
      if (!visible(e) || /^(BUTTON|INPUT|svg|path)$/i.test(e.tagName) || e.closest('svg')) { return false; }
      var t = norm(e.innerText);
      return t && !/待選|已選|可選/.test(t) && (!key || (kf || norm)(e.innerText).indexOf(key) >= 0);
    });
    return c.filter(function (e) { return !c.some(function (o) { return o !== e && e.contains(o); }); });
  }
  function rowText(e) { var p = e.parentElement; return tx((p && tx(p.innerText, 60).length < 40 ? p : e).innerText, 40); }
  function reactProps(e) {
    var k = Object.keys(e).filter(function (x) { return x.indexOf('__reactProps') === 0; })[0];
    return k ? e[k] : null;
  }
  /* 點清單項目：React 有 onDoubleClick 沒有 onClick 時改用雙擊 */
  function activate(e) {
    for (var a = e, i = 0; a && i < 4; i++, a = a.parentElement) {
      var p = reactProps(a);
      if (p && (p.onClick || p.onDoubleClick || p.onMouseDown)) {
        if (p.onClick) { a.click(); }
        else if (p.onDoubleClick) { a.dispatchEvent(new MouseEvent('dblclick', { bubbles: true })); }
        else { a.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); a.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); }
        return;
      }
    }
    e.click();
  }
  function digits(s) { return norm(s).replace(/\D/g, ''); }
  /* 選編號：請選擇 → 清掉已選欄位留下的 → 打關鍵字、按視窗裡的搜尋 → 把符合的移到已選 → 確定。
     不用「>>」全部加入（清單沒篩選成功時會把所有編號都加進條件） */
  async function pickCode(root, value) {
    var label = '編號', kf = codeKey;
    var b = picker(root);
    if (!b) { throw new Error('找不到「編號／名稱」的「請選擇」按鈕'); }
    b.click();
    var kw = await waitFor(keywordInput, 5000);
    if (!kw) { throw new Error('按了「請選擇」，但沒有出現選編號視窗'); }
    var pop = popupOf(kw);
    if (!pop) { throw new Error('選編號視窗裡找不到「確定」按鈕'); }
    var PN = panels(pop);
    if (!PN) { throw new Error('選編號視窗裡找不到「可選」清單'); }
    for (var k = 0; k < 60; k++) {
      var rs = itemsIn(PN.right, '');
      if (!rs.length) { break; }
      var rb0 = rs.length;
      activate(rs[0]);
      if (!await waitFor(function () { return itemsIn(PN.right, '').length < rb0; }, 2000)) {
        throw new Error('選編號視窗的已選欄位裡有上一次留下的（' + esc(rowText(rs[0])) + '），無法自動移除。請手動移除後按確定，再按「開始批次登錄」');
      }
    }
    var key = kf(value);
    setValue(kw, value);
    var sig0 = norm(PN.left.innerText);
    var sb = await waitFor(function () { var x = buttons(pop, '搜尋')[0]; return x && enabled(x) ? x : null; }, 3000);
    if (sb) { sb.click(); }
    if (!await waitFor(function () { return norm(PN.left.innerText) !== sig0; }, 3000)) {
      kw.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, bubbles: true }));
      var fm = kw.closest('form');
      if (fm && fm.requestSubmit) { try { fm.requestSubmit(); } catch (e) { } }
      await waitFor(function () { return norm(PN.left.innerText) !== sig0; }, 3000);
    }
    var last = -1, same = 0;
    await waitFor(function () {  /* 清單連續 3 次（約 0.3 秒）不變＝篩選完 */
      var n = itemsIn(PN.left, key, kf).length;
      same = n === last ? same + 1 : 0;
      last = n;
      return same >= 3;
    }, 8000, 100);
    var L = itemsIn(PN.left, key, kf);
    /* 找不到時改用「只比數字」再找一次（寫法不同）；編號有英文字母的不行：501030101B 只比數字會連 501030101A 一起選進來 */
    if (!L.length && !/[A-Za-z]/.test(value)) { kf = digits; key = kf(value); L = itemsIn(PN.left, key, kf); }
    if (!L.length) { throw new Error('「' + label + '」清單中找不到「' + value + '」。請確認編號，或自己手動登錄這幾筆'); }
    var en0 = PN.arrows.filter(enabled);
    var allBtn = !itemsIn(PN.right, '').length && en0.length === 1 ? en0[0] : null;
    var filtered = function () {
      return PN.left.innerText.split('\n').map(function (s) { return s.trim(); })
        .filter(function (s) { return s && !/待選|已選|可選/.test(norm(s)); })
        .every(function (s) { return kf(s).indexOf(key) >= 0; });
    };
    /* 逐一移過去：點了沒移動時依序改試 ① 點完新變成能按的箭頭（「>」）② 雙擊 ③ 清單確定只剩這個編號時才按「>>」。
       系統「點一下只會選取」：以前點完先乾等 1.5 秒確定沒移過去才按「>」，每個編號都白等；
       現在點完同時看「移過去了」和「>」變成能按，哪個先出現就馬上處理 */
    for (var n = 0; n < 60; n++) {
      var left = itemsIn(PN.left, key, kf);
      if (!left.length) { break; }
      var lb = left.length, rb = itemsIn(PN.right, key, kf).length;
      var movedFn = function () { return itemsIn(PN.left, key, kf).length < lb || itemsIn(PN.right, key, kf).length > rb; };
      var before = PN.arrows.filter(enabled);
      var newlyFn = function () { return PN.arrows.filter(enabled).filter(function (x) { return before.indexOf(x) < 0; }); };
      var moved = false, how = '';
      /* 上一個編號是用雙擊加入的：這次直接雙擊（這種視窗的箭頭一直能按，看不出點一下有沒有用，不然每次都要等 1.5 秒） */
      if (S.pickHow === 'dbl') {
        left[0].dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
        moved = await waitFor(movedFn, 1500, 40);
        if (moved) { how = 'dbl'; }
      }
      if (!moved) {
        activate(left[0]);
        var st0 = await waitFor(function () { return movedFn() ? 'moved' : newlyFn().length === 1 ? 'arrow' : null; }, 1500, 40);
        moved = st0 === 'moved';
        how = moved ? 'click' : '';
        if (st0 === 'arrow') {
          await sleep(40);
          moved = movedFn();  /* 點一下其實有移過去（只是箭頭先變了）就不用再按 */
          how = moved ? 'click' : '';
          if (!moved) { newlyFn()[0] && newlyFn()[0].click(); moved = await waitFor(movedFn, 2000, 40); how = 'arrow'; }
        }
      }
      if (!moved) {
        var newly = newlyFn();
        if (newly.length === 1) { newly[0].click(); moved = await waitFor(movedFn, 2000, 40); how = 'arrow'; }
      }
      if (!moved) {
        var cur = itemsIn(PN.left, key, kf)[0];
        if (cur) { cur.dispatchEvent(new MouseEvent('dblclick', { bubbles: true })); moved = await waitFor(movedFn, 2000, 40); how = 'dbl'; }
      }
      if (!moved && allBtn && n === 0 && filtered()) { allBtn.click(); moved = await waitFor(movedFn, 2000, 40); how = 'all'; }
      if (!moved) { throw new Error('在選編號清單點了「' + esc(rowText(left[0])) + '」，但沒有加入已選欄位'); }
      S.pickHow = how;  /* 記住這次成功的做法（只有雙擊會被優先使用；其他做法本來就不用等） */
      if (!itemsIn(PN.left, key, kf).length) { break; }
    }
    buttons(pop, '確定')[0].click();
    await waitFor(function () { return !keywordInput(); }, 4000, 50);
    await sleep(200);
  }
  function closePickPopup() {
    var kw = keywordInput(), pop = kw && popupOf(kw), c = pop && buttons(pop, '關閉')[0];
    if (c) { c.click(); }
  }
  function tableSig() {
    var T = findTable();
    return T ? arr(T.tb.querySelectorAll('tbody tr')).map(function (tr) { return tr.innerText; }).join('|') : '';
  }
  async function waitTable(sig, ms) {
    await waitFor(function () { var s = tableSig(); return s && s !== sig; }, ms);
    var last = null, same = 0;
    await waitFor(function () { var s = tableSig(); same = s === last ? same + 1 : 0; last = s; return same >= 4; }, 5000);
  }
  /* 結果超過一頁：每頁筆數改成 100（沒有就選最大的） */
  async function setPageSize(root) {
    var cbs = arr(root.querySelectorAll('input[role=combobox],input[aria-autocomplete]')).filter(function (e) {
      if (!visible(e) || P.contains(e)) { return false; }
      for (var a = e, i = 0; i < 6 && a; i++, a = a.parentElement) { if (/每頁/.test(a.innerText || '')) { return true; } }
      return false;
    });
    var inp = cbs[cbs.length - 1];
    if (!inp) { return; }
    function getOpts() {
      var o = arr(D.querySelectorAll('[role=option]')).filter(function (e) { return visible(e) && !P.contains(e) && num(e.innerText) > 0; });
      return o.length ? o : null;
    }
    var box = inp.closest('.MuiAutocomplete-root') || inp.parentElement;
    var ob = box.querySelector('button[aria-label="Open"]') || box.querySelector('button');
    if (ob) { ob.click(); } else { inp.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); }
    var opts = await waitFor(getOpts, 2000);
    if (!opts) {
      inp.focus();
      inp.dispatchEvent(new MouseEvent('mousedown', { bubbles: true }));
      inp.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', code: 'ArrowDown', keyCode: 40, bubbles: true }));
      opts = await waitFor(getOpts, 2000);
    }
    if (!opts) { return; }
    var best = opts.filter(function (e) { return num(e.innerText) === 100; })[0] ||
      opts.reduce(function (m, e) { return num(e.innerText) > num(m.innerText) ? e : m; });
    if (num(inp.value) === num(best.innerText)) {
      inp.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', keyCode: 27, bubbles: true }));
      return;
    }
    var sig = tableSig();
    best.click();
    await waitTable(sig, 6000);
  }
  function semInputs(root) {
    var ins = arr(root.querySelectorAll('input')).filter(visible);
    var a = ins.filter(function (e) { return /SemStart$/i.test(e.getAttribute('name') || ''); })[0];
    var z = ins.filter(function (e) { return /SemEnd$/i.test(e.getAttribute('name') || ''); })[0];
    return a && z ? [a, z] : null;
  }

  /* ---------- 清單 ----------
     一行一筆「編號 分號」；分號可寫 180、180-185、180,182。第一行 #PTOOL物品報廢／#PTOOL財產報廢 決定類別（自己打的可以不寫）。
     同一編號、分號連續的合併成一批（最多 100 筆） */
  if (!S.batch) { try { S.batch = JSON.parse(sessionStorage.getItem(BKEY)) || null; } catch (e) { S.batch = null; } }
  if (!S.batch) { S.batch = { text: '', dm: '', groups: [] }; }
  function saveBatch() { try { sessionStorage.setItem(BKEY, JSON.stringify(S.batch)); } catch (e) { } }
  function pad7(s) { s = String(s); return /^\d+$/.test(s) && s.length < 7 ? ('0000000' + s).slice(-7) : s; }
  function cmp(a, b) { return a < b ? -1 : a > b ? 1 : 0; }
  function listKind(text) { var m = String(text || '').normalize('NFKC').match(/#PTOOL\s*(財產|物品)/); return m ? m[1] : ''; }
  function parseBatch(text) {
    var items = [], errs = [], seen = {};
    if (/#PTOOL[^\n]*移動/.test(String(text || '').normalize('NFKC'))) {
      return { groups: [], errs: ['這是移動單的清單，請改用「財產／物品移動」書籤。這個書籤只做報廢。'], count: 0, kind: '' };
    }
    String(text || '').replace(/\r/g, '').split('\n').forEach(function (raw, li) {
      var ln = raw.normalize('NFKC').trim(), no = '第 ' + (li + 1) + ' 行';
      if (!ln || ln.charAt(0) === '#') { return; }
      var t = ln.split(/[\t ]+/);
      if (t.length < 2) { errs.push(no + '：要有「編號 分號」'); return; }
      if (/移動|保管/.test(ln) || t.length > 2 && !/^[\d,，、~\-]+$/.test(t[2])) {
        errs.push(no + '：多了「' + t.slice(2).join(' ') + '」。報廢只要「編號 分號」（這可能是移動單的清單）');
        return;
      }
      t.slice(1).join(',').split(/[,，、]/).forEach(function (part) {
        if (!part) { return; }
        var m = part.match(/^(\d+)[-~](\d+)$/), list = [];
        if (m) {
          var a = +m[1], z = +m[2];
          if (z < a || z - a > 2000) { errs.push(no + '：分號範圍「' + part + '」不對'); return; }
          for (var n = a; n <= z; n++) { list.push(String(n)); }
        } else { list.push(part.replace(/^0+(?=\d)/, '')); }
        list.forEach(function (s) {
          var k = codeKey(t[0]) + '|' + subKey(s);
          if (!seen[k]) { seen[k] = 1; items.push({ code: t[0], sub: s }); }
        });
      });
    });
    items.sort(function (x, y) { return cmp(codeKey(x.code), codeKey(y.code)) || ((+x.sub) - (+y.sub)) || cmp(x.sub, y.sub); });
    var groups = [], g = null;
    items.forEach(function (it) {
      var n = /^\d+$/.test(it.sub) ? +it.sub : null;
      if (g && n !== null && g.last !== null && n === g.last + 1 && g.subs.length < 100 && codeKey(g.code) === codeKey(it.code)) {
        g.subs.push(it.sub); g.last = n; g.to = it.sub; return;
      }
      g = { code: it.code, from: it.sub, to: it.sub, subs: [it.sub], last: n, status: '', note: '' };
      groups.push(g);
    });
    return { groups: groups, errs: errs, count: items.length, kind: listKind(text) };
  }
  function gsig(g) { return [codeKey(g.code), g.from, g.to].join('|'); }
  function inBatch(g, code, sub) {
    var sk = subKey(sub), ck = codeKey(g.code);
    if (!g.subs.some(function (s) { return subKey(s) === sk; })) { return false; }
    return code === ck || ck.indexOf(code + '-') === 0 || code.indexOf(ck + '-') === 0;
  }
  function batchRows(g) {
    var T = findTable(), out = [];
    if (!T) { return out; }
    arr(T.tb.querySelectorAll('tbody tr')).forEach(function (tr, idx) {
      var td = tr.children;
      if (td.length <= Math.max(T.ci, T.si)) { return; }
      var code = codeKey(String(td[T.ci].innerText).split('/')[0]), sub = td[T.si].innerText;
      /* 暫存後核取方塊「消失」：可能只是藏起來或停用 → 看不到或停用的都當成沒有 */
      var cb = tr.querySelector('input[type=checkbox]');
      if (cb && (cb.disabled || !visible(cb) || !visible(cb.parentElement || cb))) { cb = null; }
      out.push({ tr: tr, idx: idx, key: rowKey(tr, T), sub: sub, cb: cb, hit: inBatch(g, code, sub) });
    });
    return out;
  }
  /* 勾這一批：不在這批但勾著的先取消（設定異動資料會套用到所有勾選的列）；沒有核取方塊的＝之前已暫存 */
  async function checkBatch(g) {
    if (!findTable()) { return { err: 1 }; }
    var rows = batchRows(g), seen = {}, before = 0, targets = [], extras = [];
    rows.forEach(function (r) {
      if (r.hit) {
        seen[subKey(r.sub)] = 1;
        if (!r.cb) { before++; paint(r.tr, '#E1E9FA'); } else { targets.push(r); paint(r.tr, '#E0F2E8'); }
      } else if (r.cb && r.cb.checked) { extras.push(r); }
    });
    var i;
    for (i = 0; i < extras.length; i++) { await setBox(extras[i], false); }
    for (i = 0; i < targets.length; i++) { await setBox(targets[i], true); }
    await sleep(400);
    for (i = 0; i < targets.length; i++) { await setBox(targets[i], true); }
    function badList(list, want) { return list.filter(function (t) { var c = rowCheckbox(t.idx, t.key); return c && c.checked !== want; }); }
    var stuck = badList(targets, true);
    return { targets: targets.length, before: before, bad: stuck.length, stuck: stuck, extra: badList(extras, false).length,
      missing: g.subs.filter(function (s) { return !seen[subKey(s)]; }) };
  }

  /* ---------- 設定視窗「輸入批次異動設定」：只選「*處理方式」，再按確定 ---------- */
  function stripCode(s) { return String(s || '').trim().replace(/^[0-9A-Za-z][0-9A-Za-z\-_.]*\s+/, ''); }
  function optsOf(inp) {
    var id = inp.getAttribute('aria-controls'), box = id && D.getElementById(id);
    return arr((box || D).querySelectorAll('[role=option]')).filter(function (e) { return visible(e) && !P.contains(e); });
  }
  /* 下拉（MUI Autocomplete）：打字 → 等選項 → 選唯一符合的；判斷不了就請使用者手動選，選好自動繼續 */
  async function comboSelect(inp, value) {
    var key = norm(value), warn = '';
    function same(t) { return norm(t) === key || norm(stripCode(t)) === key; }
    function dupFirst(list) {
      var k0 = norm(stripCode(list[0].innerText));
      if (list.every(function (e) { return norm(stripCode(e.innerText)) === k0; })) {
        warn = '處理方式「' + value + '」有 ' + list.length + ' 個相同的選項，已選第一個';
        return list[0];
      }
      return null;
    }
    function choose(o) {
      warn = '';
      var ex = o.filter(function (e) { return same(e.innerText); });
      if (ex.length === 1) { return ex[0]; }
      if (ex.length > 1) { return dupFirst(ex); }
      var co = o.filter(function (e) { return norm(e.innerText).indexOf(key) >= 0; });
      if (co.length === 1) { return co[0]; }
      return co.length > 1 ? dupFirst(co) : null;
    }
    inp.focus();
    setValue(inp, value);
    var o = await waitFor(function () { var x = optsOf(inp); return x.length ? x : null; }, 3000);
    if (!o) {
      inp.dispatchEvent(new KeyboardEvent('keydown', { key: 'ArrowDown', code: 'ArrowDown', keyCode: 40, bubbles: true }));
      await waitFor(function () { return optsOf(inp).length; }, 3000);
    }
    var last = -1, n0 = 0;
    await waitFor(function () { var n = optsOf(inp).length; n0 = n === last ? n0 + 1 : 0; last = n; return n0 >= 3; }, 4000);
    var best = choose(optsOf(inp));
    if (best) {
      var bt = best.innerText;
      best.click();
      if (await waitFor(function () { return same(inp.value) || norm(inp.value) === norm(bt); }, 2000)) { return warn; }
    }
    var cnt = optsOf(inp).length;
    setValue(inp, '');
    inp.style.outline = '3px solid #E39B1B';
    say('<b style="color:#8A5100">請手動選擇處理方式「' + esc(value) + '」</b>（' +
      (cnt ? '符合的選項有 ' + cnt + ' 個，無法自動判斷' : '找不到符合的選項') + '）。在設定視窗裡選好後，書籤會自動繼續；按「停止」可中止。', false);
    var r = await waitFor(function () {
      if (S.stop) { return 'stop'; }
      var v = norm(inp.value), o2 = optsOf(inp);
      return v && (!o2.length || o2.some(function (e) { return norm(e.innerText) === v; })) ? 'ok' : null;
    }, 600000, 300);
    inp.style.outline = '';
    if (r !== 'ok') { throw fatal('處理方式沒有選擇，已停止'); }
    /* 使用者手動選的值記下來，後面的批次直接用（不用每批都手動選） */
    S.batch.dm = inp.value.trim();
    setDm(S.batch.dm);
    saveBatch();
    return '';
  }
  async function fillScrapDialog() {
    function combo() {
      var c = arr(D.querySelectorAll('input[role=combobox]')).filter(function (e) {
        if (P.contains(e) || !visible(e)) { return false; }
        var pop = popupOf(e);
        return pop && !pop.querySelector('input[name$="CodeSemStart"]') && /處理方式|批次異動設定/.test(pop.innerText || '');
      });
      return c.filter(function (e) { return /處理方式/.test(prevLabel(e)); })[0] || c[0];
    }
    var inp = await waitFor(combo, 5000);
    if (!inp) { throw fatal('按了「設定異動資料」，但沒有出現設定視窗（或視窗裡找不到「處理方式」）'); }
    var dlg = popupOf(inp);
    var warn = await comboSelect(inp, S.batch.dm);
    buttons(dlg, '確定')[0].click();
    var closed = await waitFor(function () { return !inp.isConnected || !visible(inp); }, 6000);
    if (!closed) {
      var et = tx(arr(dlg.querySelectorAll('.Mui-error,[role=alert]')).map(function (e) { return e.innerText; }).join(' '), 80);
      throw fatal('按了確定，但設定視窗沒有關（' + (et || '可能有欄位沒填好') + '）。請檢查設定視窗');
    }
    return warn;
  }

  /* ---------- 批次登錄 ---------- */
  function doParse() {
    readInputs();
    syncMode();
    if (isLookup(S.batch.text)) { return doParseLookup(); }
    var pr = parseBatch(S.batch.text), old = {};
    S.batch.groups.forEach(function (g) { old[gsig(g)] = g; });
    pr.groups.forEach(function (g) {
      var o = old[gsig(g)];
      if (o && o.status !== 'run') { g.status = o.status; g.note = o.note; g.missing = o.missing; g.unchecked = o.unchecked; }
    });
    S.batch.groups = pr.groups;
    S.batch.kind = pr.kind;
    saveBatch();
    renderBatch();
    if (!S.batch.dm) { pr.errs.unshift('請選「處理方式」（設定異動資料視窗裡要選的，整批相同）'); }
    if (pr.errs.length) { say('<b>清單有問題：</b><br>' + pr.errs.map(esc).join('<br>'), true); return false; }
    if (!pr.count) { say('還沒有輸入任何一筆。', true); return false; }
    say((pr.kind ? '<b>' + pr.kind + '</b>報廢，' : '') + '共 ' + pr.count + ' 筆，分成 ' + pr.groups.length + ' 批。' +
      '打開減損異動單明細的「新增」視窗後，按「開始批次登錄」。', false);
    return true;
  }
  async function runBatch() {
    if (S.busy) { return; }
    if (!doParse()) { return; }
    var root = addDialog();
    if (!root) { say('請先在減損異動單的明細按「新增」，打開新增視窗，再按「開始批次登錄」。', true); return; }
    S.busy = true; S.stop = false;
    var groups = S.batch.groups, okN = 0, warnN = 0, kindChecked = false, pickMs = [], t0 = Date.now();
    function secs(ms) { return (ms / 1000).toFixed(1); }
    function made() {
      var b = arr((addDialog() || root).querySelectorAll('button')).filter(function (x) { return visible(x) && /已建立/.test(x.innerText || ''); })[0];
      return b ? num(b.innerText) : -1;
    }
    /* 按新增視窗的「清除」清掉搜尋條件；萬一「已建立」變少（清除連暫存都清掉）就停下來 */
    async function clearConds() {
      var clr = buttons(root, '清除')[0];
      if (!clr) { return; }
      var m0 = made();
      clr.click();
      /* 以前固定等 0.8 秒；現在等 0.3 秒，再等分號起訖被清空（清除做完了）就繼續，最多再等 0.5 秒 */
      await sleep(300);
      await waitFor(function () { var se = semInputs(addDialog() || root); return !se || (!se[0].value && !se[1].value); }, 500, 50);
      root = addDialog() || root;
      if (m0 > 0 && made() >= 0 && made() < m0) { throw fatal('按了「清除」後，「已建立」從 ' + m0 + ' 筆變成 ' + made() + ' 筆，先停下來，請檢查'); }
    }
    try {
      var lastCode = null;
      for (var gi = 0; gi < groups.length; gi++) {
        var g = groups[gi];
        /* 勾不上的（check）也不重做：多半是已經處理過，使用者會自己到系統確認 */
        if (/^(done|skip|partial|check)$/.test(g.status || '')) { continue; }
        if (S.stop) { break; }
        g.status = 'run'; g.note = ''; g.missing = []; g.unchecked = [];
        renderBatch();
        say('處理第 ' + (gi + 1) + '／' + groups.length + ' 批：' + esc(g.code) + ' 分號 ' + esc(g.from) + (g.to !== g.from ? '～' + esc(g.to) : '') + '…', false);
        var stage = 'search';
        try {
          if (lastCode === null || codeKey(lastCode) !== codeKey(g.code)) {
            lastCode = null;
            var tp = Date.now();
            await clearConds();
            await pickCode(root, g.code);
            pickMs.push(Date.now() - tp);
            lastCode = g.code;
          }
          var se = semInputs(root);
          if (!se) { throw fatal('找不到分號起訖欄位'); }
          setValue(se[0], pad7(g.from));
          setValue(se[1], pad7(g.to));
          await sleep(200);
          var sig = tableSig();
          buttons(root, '搜尋')[0].click();
          await waitTable(sig, 6000);
          var T0 = findTable();
          if (T0 && !kindChecked && S.batch.kind && T0.kind) {
            kindChecked = true;
            if (T0.kind !== S.batch.kind) {
              throw fatal('這是' + T0.kind + '的頁面，但清單是' + S.batch.kind + '報廢。請到' + S.batch.kind + '的減損頁面再做');
            }
          }
          if (T0 && morePages(tableScope(T0))) { await setPageSize(tableScope(T0)); }
          var r = await checkBatch(g);
          if (r.err) { g.status = 'fail'; g.note = '搜尋結果是空的（編號或分號不對？或已經報廢過）'; continue; }
          g.missing = r.missing;
          if (r.extra) { throw fatal('有 ' + r.extra + ' 筆不在這批、但取消不掉的勾選，為了不設定錯，先停下來'); }
          if (!r.targets) {
            g.status = r.before ? 'skip' : 'fail';
            g.note = r.before ? '之前已設定過' : '搜尋結果裡沒有這些分號（可能已經報廢過）';
            continue;
          }
          /* 勾不上的：記下來、跳過（不停下來）。多半是已經處理過，使用者再到系統搜尋確認 */
          var stuckKey = {};
          r.stuck.forEach(function (t) { stuckKey[t.key] = 1; });
          var subsOf = function (list) { return list.map(function (t) { return subKey(t.sub); }); };
          g.unchecked = subsOf(r.stuck);
          if (r.bad >= r.targets) {
            g.status = 'check';
            g.note = '勾不上分號 ' + g.unchecked.join('、') + '（可能已經處理過），請到系統確認' +
              (r.missing.length ? '；找不到分號 ' + r.missing.join('、') : '');
            continue;
          }
          stage = 'dialog';
          var before = made();
          var sb = buttons(root, '設定異動資料')[0];
          if (!sb) { throw fatal('找不到「設定異動資料」按鈕'); }
          sb.click();
          var dw = await fillScrapDialog();
          if (dw) { warnN++; }
          /* 暫存成功：這批有勾的列都沒有（看得到、可用的）核取方塊了，或「已建立」增加了這些筆數 */
          var want = r.targets - r.bad;
          if (!await waitFor(function () {
            return !batchRows(g).some(function (x) { return x.hit && x.cb && !stuckKey[x.key]; }) || (before >= 0 && made() >= before + want);
          }, 8000)) {
            throw fatal('按了確定，但這批的列看起來沒有變成已暫存（已建立：' + before + ' → ' + made() + ' 筆）');
          }
          /* 勾不上的列如果後來還是一起暫存了（系統慢一步勾上），就不用再確認 */
          g.unchecked = subsOf(batchRows(g).filter(function (x) { return x.hit && x.cb && stuckKey[x.key]; }));
          okN += r.targets - g.unchecked.length;
          g.status = r.missing.length || g.unchecked.length ? 'partial' : 'done';
          g.note = [r.before ? r.before + ' 筆之前已設定' : '', r.missing.length ? '找不到分號 ' + r.missing.join('、') : '',
            g.unchecked.length ? '勾不上分號 ' + g.unchecked.join('、') + '（可能已經處理過），請到系統確認' : '',
            dw ? '⚠ ' + dw + '，請確認' : ''].filter(Boolean).join('；');
        } catch (err) {
          /* 停下來的（頁面不對、設定視窗有問題…）不算這批登錄失敗：維持待處理，不會被「複製結果」當成無法登錄 */
          var halt = err.fatal || stage === 'dialog' || S.stop;
          g.status = halt ? '' : 'fail';
          g.note = (halt ? '停在這一批：' : '') + String(err.message || err);
          if (stage === 'search') { closePickPopup(); await sleep(300); lastCode = null; }
          if (halt) { throw err; }
        } finally {
          saveBatch();
          renderBatch();
        }
      }
      var cnt = { done: 0, partial: 0, skip: 0, check: 0, fail: 0 }, toCheck = [];
      groups.forEach(function (x) {
        if (cnt[x.status] !== undefined) { cnt[x.status]++; }
        if ((x.unchecked || []).length) { toCheck.push(esc(x.code) + ' 分號 ' + x.unchecked.map(esc).join('、')); }
      });
      say((S.stop ? '<b>已停止。</b>' : '<b>批次登錄做完了。</b>') + '這次暫存 ' + okN + ' 筆；' +
        '✅ ' + cnt.done + ' 批、⚠ ' + cnt.partial + ' 批、⏭ ' + cnt.skip + ' 批、❓ ' + cnt.check + ' 批、❌ ' + cnt.fail + ' 批。' +
        '<br><span style="color:#5A6676">共用時 ' + secs(Date.now() - t0) + ' 秒' + (pickMs.length ? '；選編號 ' + pickMs.length + ' 次，平均 ' +
          secs(pickMs.reduce(function (a, b) { return a + b; }, 0) / pickMs.length) + ' 秒、最久 ' + secs(Math.max.apply(null, pickMs)) + ' 秒' : '') + '</span>' +
        (toCheck.length ? '<br><b style="color:#2D52B3">勾不上、已跳過（可能已經處理過），請到系統搜尋確認：</b><br>' + toCheck.join('<br>') : '') +
        (warnN ? '<br><b style="color:#8A5100">有 ' + warnN + ' 批的處理方式有相同的選項，已選第一個，請在確認頁檢查。</b>' : '') +
        '<br>按「<b>複製結果</b>」，貼回報廢需求單比對程式的「貼上登錄結果…」，登錄不了的會標成「無法登錄」。' +
        '<br>請檢查後自己按「下一步」，在確認頁看過再按「完成」。', false);
    } catch (err) {
      say('<b style="color:#B42318">' + esc(err.message || err) + '</b><br>處理好之後按「開始批次登錄」，會從沒做完的那批繼續（已暫存的不會重做）。', false);
    } finally {
      S.busy = false;
    }
  }
  /* 結果（給比對程式的「貼上登錄結果」）：一行一筆 編號<Tab>分號<Tab>成功/失敗/待確認<Tab>原因。
     待確認＝勾不上、已跳過（比對程式不會標成無法登錄，只列出來請使用者到系統確認） */
  function resultText() {
    var lines = ['#PTOOL報廢結果'], left = 0, bad = 0, unsure = 0;
    function clean(s) { return String(s || '').replace(/[\t\r\n]+/g, ' '); }
    S.batch.groups.forEach(function (g) {
      if (!/^(done|partial|skip|check|fail)$/.test(g.status || '')) { left += g.subs.length; return; }
      var miss = {}, stuck = {};
      (g.missing || []).forEach(function (s) { miss[subKey(s)] = 1; });
      (g.unchecked || []).forEach(function (s) { stuck[subKey(s)] = 1; });
      g.subs.forEach(function (s) {
        var k = subKey(s), st, why;
        if (g.status === 'fail') { st = '失敗'; why = g.note; }
        else if (miss[k]) { st = '失敗'; why = '搜尋結果裡沒有這個分號'; }
        else if (stuck[k]) { st = '待確認'; why = '勾不上，已跳過（可能已經處理過），請到系統確認'; }
        else { st = '成功'; why = g.status === 'skip' ? '之前已設定' : ''; }
        if (st === '失敗') { bad++; }
        if (st === '待確認') { unsure++; }
        lines.push([g.code, s, st, clean(why)].join('\t'));
      });
    });
    return { text: lines.join('\n'), left: left, bad: bad, unsure: unsure, n: lines.length - 1 };
  }
  /* 放進剪貼簿（新增視窗的焦點鎖可能讓選取失敗，所以用 copy 事件直接放）；失敗時顯示文字框讓使用者自己複製 */
  function copyOut(text) {
    var o = R('bout'), ok = false;
    function cp(ev) { ev.clipboardData.setData('text/plain', text); ev.preventDefault(); }
    D.addEventListener('copy', cp);
    try { ok = D.execCommand('copy'); } catch (e) { ok = false; }
    D.removeEventListener('copy', cp);
    o.value = text;
    o.style.display = ok ? 'none' : '';
    return ok;
  }
  function copyResults() {
    if (isLookup(R('bin').value)) {
      var q = lookupText();
      if (!q.n) { say('還沒有查詢結果。先按「開始查詢」。', true); return; }
      var ok2 = copyOut(q.text);
      say((ok2 ? '<b>已複製查詢結果</b>' : '<b style="color:#B42318">無法自動複製</b>，請在下面的框按 Ctrl+A、Ctrl+C') +
        '：共 ' + q.n + ' 筆，查到單號 ' + q.found + ' 筆' + (q.left ? '；還有 ' + q.left + ' 筆沒查（沒列入）' : '') +
        '。<br><b>請回到「報廢需求單比對」程式</b>：程式會自動偵測剛複製的結果，問你要不要匯入。', !ok2);
      return;
    }
    var r = resultText();
    if (!r.n) { say('還沒有登錄結果。先按「開始批次登錄」。', true); return; }
    var ok = copyOut(r.text);
    say((ok ? '<b>已複製登錄結果</b>' : '<b style="color:#B42318">無法自動複製</b>，請在下面的框按 Ctrl+A、Ctrl+C') +
      '：共 ' + r.n + ' 筆，失敗 ' + r.bad + ' 筆' + (r.unsure ? '，待確認（勾不上）' + r.unsure + ' 筆' : '') +
      (r.left ? '；還有 ' + r.left + ' 筆沒處理（沒列入）' : '') +
      '。<br><b>請回到「報廢需求單比對」程式</b>：程式會自動偵測剛複製的結果，問你要不要匯入（或按「貼上登錄結果…」）。', !ok);
  }
  function renderBatch() {
    var el = R('blist');
    if (!el) { return; }
    if (isLookup(S.batch.text)) { renderLookup(); return; }
    var b = S.batch, icons = { '': '⬜', run: '⏳', done: '✅', partial: '⚠', skip: '⏭', check: '❓', fail: '❌' }, n = 0, d = 0;
    b.groups.forEach(function (g) { n += g.subs.length; if (/done|partial|skip|check/.test(g.status)) { d++; } });
    var html = b.groups.length ? '<b>' + (b.kind ? '【' + esc(b.kind) + '】' : '') + '共 ' + n + ' 筆、分成 ' + b.groups.length + ' 批；已處理 ' + d + ' 批</b><br>' : '';
    b.groups.forEach(function (g) {
      html += (icons[g.status || ''] || '⬜') + ' ' + esc(g.code) + ' 分號 ' + esc(g.from) + (g.to !== g.from ? '～' + esc(g.to) : '') +
        '（' + g.subs.length + ' 筆）' + (g.note ? ' <span style="color:#8A5100">' + esc(g.note) + '</span>' : '') + '<br>';
    });
    if (b.groups.length) { html += '<span style="color:#5A6676">⬜ 待處理 ⏳ 處理中 ✅ 已暫存 ⚠ 部分沒暫存 ⏭ 之前已設定 ❓ 勾不上（請到系統確認）❌ 失敗</span>'; }
    el.innerHTML = html;
  }
  function readInputs() { S.batch.text = R('bin').value; S.batch.dm = R('dm').value.trim(); }
  /* 處理方式下拉：選項裡沒有的值（上次手動選的）就加一個選項 */
  function setDm(v) {
    var sel = R('dm');
    v = String(v || '');
    if (v && !arr(sel.options).some(function (o) { return o.value === v; })) {
      var o = D.createElement('option'); o.value = v; o.textContent = v; sel.appendChild(o);
    }
    sel.value = v;
  }

  /* ---------- 查當時單號（無法登錄的品項多半以前報廢過）----------
     清單第一行 #PTOOL查減損單號（比對程式「查當時單號…」產生）。在物品異動單列表頁的「入帳/取消入帳」分頁：
     每個編號：清除 → 請選擇選編號；每個分號：分號起訖都填這個分號 → 搜尋 → 讀結果表格（一列一張異動單：
     管理機關｜異動單號｜案名｜異動類別｜入帳日期｜操作），留下異動類別含「減損」的單號。
     一列是一整張單，看不出哪個分號在哪張單，所以一次只查一個分號。
     只按清除、請選擇（選編號視窗）、搜尋、每頁筆數；不按新增、查看、入帳、製作報表、產製匯入。 */
  var LOOK_HEADER = '#PTOOL查減損單號', LOOK_RESULT = '#PTOOL減損單號結果';
  function isLookup(t) { return String(t || '').normalize('NFKC').indexOf(LOOK_HEADER) >= 0; }
  function itemKey(it) { return codeKey(it.code) + '|' + subKey(it.sub); }
  function doParseLookup() {
    var pr = parseBatch(S.batch.text), old = {}, items = [];
    (S.batch.look || []).forEach(function (it) { old[itemKey(it)] = it; });
    pr.groups.forEach(function (g) {
      g.subs.forEach(function (s) {
        var it = { code: g.code, sub: s, status: '', docs: '', names: '', date: '', note: '' }, o = old[itemKey(it)];
        if (o && o.status !== 'run') { it.status = o.status; it.docs = o.docs; it.names = o.names || ''; it.date = o.date; it.note = o.note; }
        items.push(it);
      });
    });
    S.batch.look = items;
    saveBatch();
    renderBatch();
    if (pr.errs.length) { say('<b>清單有問題：</b><br>' + pr.errs.map(esc).join('<br>'), true); return false; }
    if (!items.length) { say('還沒有輸入任何一筆。', true); return false; }
    say('<b>查當時單號</b>：共 ' + items.length + ' 筆。在物品異動單列表頁切到「入帳/取消入帳」分頁，按「開始查詢」。', false);
    return true;
  }
  /* 追蹤系統送出的資料請求（XHR、fetch）：按搜尋後等「有請求送出 → 這些請求都回來了」，
     不用靠「結果表格變了」判斷（連續幾個分號常在同一張單，結果一模一樣，看不出有沒有查完） */
  var NET = W.__pscrapNet;
  function hookNet() {
    if (NET) { return; }
    NET = W.__pscrapNet = { seq: 0, open: {} };
    function track() { var id = ++NET.seq; NET.open[id] = 1; return function () { delete NET.open[id]; }; }
    var X = W.XMLHttpRequest && W.XMLHttpRequest.prototype;
    if (X && X.send) {
      var send0 = X.send;
      X.send = function () {
        var fin = track();
        this.addEventListener('loadend', fin);
        try { return send0.apply(this, arguments); } catch (e) { fin(); throw e; }
      };
    }
    if (W.fetch) {
      var fetch0 = W.fetch;
      W.fetch = function () {
        var fin = track(), p;
        try { p = fetch0.apply(this, arguments); } catch (e) { fin(); throw e; }
        return p.then(function (r) { fin(); return r; }, function (e) { fin(); throw e; });
      };
    }
  }
  function netBusySince(s0) { return Object.keys(NET.open).some(function (id) { return +id > s0; }); }
  /* 結果表格：標題有「異動單號」 */
  function docTable() {
    var T = null;
    arr(D.querySelectorAll('table')).forEach(function (tb) {
      if (T || !visible(tb) || P.contains(tb)) { return; }
      var h = headers(tb), no = h.indexOf('異動單號');
      if (no < 0) { h.forEach(function (t, i) { if (no < 0 && /單號$/.test(t)) { no = i; } }); }
      if (no < 0) { return; }
      var ty = -1, dt = -1, nm = h.indexOf('案名');
      h.forEach(function (t, i) { if (ty < 0 && /類別/.test(t)) { ty = i; } if (dt < 0 && /入帳日期/.test(t)) { dt = i; } });
      T = { tb: tb, no: no, type: ty, date: dt, name: nm };
    });
    return T;
  }
  function docSig() { var T = docTable(); return T ? arr(T.tb.querySelectorAll('tbody tr')).map(function (tr) { return tr.innerText; }).join('|') : '(無表格)'; }
  async function docStable() {
    var last = null, same = 0;
    await waitFor(function () { var s = docSig(); same = s === last ? same + 1 : 0; last = s; return same >= 2; }, 4000, 100);
  }
  function readDocs() {
    var T = docTable(), out = [];
    if (!T) { return out; }
    arr(T.tb.querySelectorAll('tbody tr')).forEach(function (tr) {
      var td = tr.children;
      if (td.length <= T.no) { return; }
      var no = tx(td[T.no].innerText, 40);
      if (!no || /查無|無資料|沒有資料/.test(no)) { return; }
      out.push({ no: no, type: T.type >= 0 && td[T.type] ? tx(td[T.type].innerText, 20) : '',
        date: T.date >= 0 && td[T.date] ? tx(td[T.date].innerText, 20) : '',
        name: T.name >= 0 && td[T.name] ? tx(td[T.name].innerText, 80) : '' });
    });
    return out;
  }
  function searchRoot() {
    var se = semInputs(D);
    for (var a = se && se[0]; a && a !== D.body; a = a.parentElement) {
      if (buttons(a, '搜尋').length && picker(a)) { return a; }
    }
    return null;
  }
  function accountTab() {
    var t = arr(D.querySelectorAll('[role=tab]')).filter(function (x) { return visible(x) && !P.contains(x) && /入帳\/取消入帳/.test(norm(x.innerText)); })[0];
    if (!t) { return 'none'; }
    return t.getAttribute('aria-selected') === 'true' || /Mui-selected/.test(t.className || '') ? 'on' : 'off';
  }
  async function searchDocs(root) {
    var s0 = NET.seq, sig = docSig();
    buttons(root, '搜尋')[0].click();
    if (await waitFor(function () { return NET.seq > s0; }, 1500, 30)) {
      await waitFor(function () { return !netBusySince(s0); }, 15000, 50);
      await sleep(100);
    } else {
      await waitFor(function () { return docSig() !== sig; }, 4000, 100);  /* 看不到請求：退回「表格變了」判斷 */
    }
    await docStable();
    var more = morePages(D);
    if (more) {
      await setPageSize(D);
      await docStable();
      more = morePages(D);
    }
    return { docs: readDocs(), more: more };
  }
  async function runLookup() {
    if (S.busy) { return; }
    if (!doParse()) { return; }
    if (addDialog()) { say('請先關掉「新增」視窗，在異動單列表頁查詢。', true); return; }
    var tab = accountTab();
    if (tab === 'off') { say('請先切到「<b>入帳/取消入帳</b>」分頁（以前報廢的單在那裡），再按「開始查詢」。', true); return; }
    var root = searchRoot();
    if (!root) { say('找不到搜尋條件（物品編號的「請選擇」、分號起訖）。請在物品異動單列表頁使用。', true); return; }
    hookNet();
    S.busy = true; S.stop = false;
    var items = S.batch.look, t0 = Date.now(), lastCode = null, n = 0;
    try {
      for (var i = 0; i < items.length; i++) {
        var it = items[i];
        if (it.status && it.status !== 'run') { continue; }
        if (S.stop) { break; }
        it.status = 'run'; it.note = ''; it.docs = ''; it.names = ''; it.date = '';
        renderBatch();
        say('查第 ' + (i + 1) + '／' + items.length + ' 筆：' + esc(it.code) + ' 分號 ' + esc(it.sub) + '…', false);
        var stage = 'pick';
        try {
          if (lastCode === null || codeKey(lastCode) !== codeKey(it.code)) {
            lastCode = null;
            var clr = buttons(root, '清除')[0];
            if (clr) {
              clr.click();
              await sleep(300);
              await waitFor(function () { var se = semInputs(root); return !se || (!se[0].value && !se[1].value); }, 500, 50);
            }
            root = searchRoot() || root;
            await pickCode(root, it.code);
            lastCode = it.code;
          }
          stage = 'search';
          var se = semInputs(root);
          if (!se) { throw fatal('找不到分號起訖欄位'); }
          setValue(se[0], pad7(it.sub));
          setValue(se[1], pad7(it.sub));
          await sleep(100);
          var r = await searchDocs(root), all = r.docs;
          var scrap = all.filter(function (d) { return !d.type || /減損/.test(d.type); });
          var uniq = function (list) { return list.filter(function (x, k) { return x && list.indexOf(x) === k; }); };
          if (scrap.length) {
            it.status = 'found';
            /* 單號和案名一張單一組，順序對齊（案名可能重複，不能各自去重） */
            var nos = uniq(scrap.map(function (d) { return d.no; }));
            it.docs = nos.join('、');
            it.names = nos.map(function (no) { return scrap.filter(function (d) { return d.no === no; })[0].name; }).join('、');
            it.date = uniq(scrap.map(function (d) { return d.date; })).join('、');
          } else if (all.length) {
            it.status = 'other';
            it.note = '有 ' + all.length + ' 張單，但不是減損（類別：' + uniq(all.map(function (d) { return d.type; })).join('、') + '）';
          } else {
            it.status = 'none';
            it.note = '查無異動單';
          }
          if (r.more) { it.note = [it.note, '超過一頁，只讀了第一頁'].filter(Boolean).join('；'); }
        } catch (err) {
          it.status = err.fatal || S.stop ? '' : 'fail';
          it.note = String(err.message || err).replace('，或自己手動登錄這幾筆', '，或到系統自己查');
          if (stage === 'pick') { closePickPopup(); await sleep(300); lastCode = null; }
          if (err.fatal) { throw err; }
        } finally {
          saveBatch();
          renderBatch();
        }
        n++;
      }
      var c = { found: 0, other: 0, none: 0, fail: 0 };
      items.forEach(function (x) { if (c[x.status] !== undefined) { c[x.status]++; } });
      say((S.stop ? '<b>已停止。</b>' : '<b>查詢做完了。</b>') + '這次查了 ' + n + ' 筆；✅ 查到 ' + c.found + ' 筆、⚠ 不是減損 ' + c.other +
        ' 筆、❌ 查無 ' + c.none + ' 筆' + (c.fail ? '、查詢失敗 ' + c.fail + ' 筆' : '') + '。' +
        '<br><span style="color:#5A6676">共用時 ' + ((Date.now() - t0) / 1000).toFixed(1) + ' 秒</span>' +
        '<br>按「<b>複製結果</b>」，回到報廢需求單比對程式的「查當時單號…」視窗貼上、匯入。', false);
    } catch (err) {
      say('<b style="color:#B42318">' + esc(err.message || err) + '</b><br>處理好之後按「開始查詢」，會從沒查完的繼續。', false);
    } finally {
      S.busy = false;
    }
  }
  function lookupText() {
    var lines = [LOOK_RESULT], left = 0, found = 0;
    function clean(s) { return String(s || '').replace(/[\t\r\n]+/g, ' '); }
    (S.batch.look || []).forEach(function (it) {
      if (!/^(found|other|none|fail)$/.test(it.status || '')) { left++; return; }
      if (it.status === 'found') { found++; }
      /* 案名放最後一欄：舊版程式讀前五欄也不會錯 */
      lines.push([it.code, it.sub, clean(it.docs), clean(it.date), clean(it.note), clean(it.names)].join('\t'));
    });
    return { text: lines.join('\n'), n: lines.length - 1, found: found, left: left };
  }
  function renderLookup() {
    var el = R('blist'), items = S.batch.look || [];
    var icons = { '': '⬜', run: '⏳', found: '✅', other: '⚠', none: '❌', fail: '❌' }, d = 0;
    items.forEach(function (it) { if (/found|other|none|fail/.test(it.status)) { d++; } });
    var html = items.length ? '<b>查當時單號：共 ' + items.length + ' 筆；已查 ' + d + ' 筆</b><br>' : '';
    items.forEach(function (it) {
      html += (icons[it.status || ''] || '⬜') + ' ' + esc(it.code) + ' 分號 ' + esc(it.sub) +
        (it.docs ? ' → <b>' + esc(it.docs) + '</b>' + (it.names ? ' ' + esc(it.names) : '') + (it.date ? '（' + esc(it.date) + '）' : '') : '') +
        (it.note ? ' <span style="color:#8A5100">' + esc(it.note) + '</span>' : '') + '<br>';
    });
    if (items.length) { html += '<span style="color:#5A6676">⬜ 待查 ⏳ 查詢中 ✅ 查到殘值處理清冊 ⚠ 有單但不是減損 ❌ 查無／失敗</span>'; }
    el.innerHTML = html;
  }
  /* 依清單切換畫面：查當時單號／批次登錄 */
  function syncMode() {
    var lk = isLookup(R('bin').value);
    R('title').textContent = lk ? '報廢（減損）｜查當時單號' : '報廢（減損）｜批次登錄';
    R('dmrow').style.display = lk ? 'none' : '';
    R('brun').textContent = lk ? '開始查詢' : '開始批次登錄';
    R('hint').textContent = lk ? '在物品異動單列表頁，切到「入帳/取消入帳」分頁，按「開始查詢」（不用打開新增視窗）。' :
      '先在這裡貼好清單、填好處理方式，再按明細的「新增」——新增視窗打開後，這裡可能無法打字（可用「從剪貼簿貼上」）。';
    R('foot').textContent = lk ? '只會選編號、填分號、按搜尋讀結果；不會按入帳、查看、新增或任何其他按鈕。' :
      '會按「設定異動資料」、選處理方式、按確定；下一步、完成由你自己按。';
  }

  /* ---------- 面板 ---------- */
  /* 處理方式的選項（和財產系統「設定異動資料」視窗的下拉選單一樣） */
  var DM_OPTS = ['變賣', '廢棄', '轉贈', '利用', '銷毀', '強制回收', '專案讓售', '其他', '交換', '回收'];
  var old = D.getElementById(PID);
  if (old) { old.parentNode.removeChild(old); }
  var P = D.createElement('div');
  P.id = PID;
  /* 霧藍柔和風格（和「報廢需求單比對」程式一樣）：只套用在這個面板裡，不影響系統頁面 */
  var CSS_ID = PID + '-css', oldCss = D.getElementById(CSS_ID);
  if (oldCss) { oldCss.parentNode.removeChild(oldCss); }
  var css = D.createElement('style');
  css.id = CSS_ID;
  var I = '#' + PID;
  css.textContent =
    I + '{position:fixed;top:70px;right:12px;width:408px;max-height:85vh;overflow:auto;z-index:2147483646;box-sizing:border-box;' +
    'background:#EDF1F6;color:#1D2633;border:1px solid #DCE2EA;border-radius:14px;' +
    'box-shadow:0 10px 30px rgba(29,38,51,.18),0 2px 6px rgba(29,38,51,.08);' +
    'font:13px/1.55 "Microsoft JhengHei UI","Microsoft JhengHei","PingFang TC","Noto Sans TC",sans-serif;padding:10px 12px 12px;text-align:left}' +
    I + ' *{box-sizing:border-box;font-family:inherit}' +
    I + ' .ps-head{display:flex;justify-content:space-between;align-items:center;margin:0 2px 8px}' +
    I + ' .ps-title{color:#1D2633;font-size:14px;font-weight:700}' +
    I + ' .ps-card{background:#fff;border:1px solid #DCE2EA;border-radius:12px;padding:10px 12px;' +
    'box-shadow:0 1px 3px rgba(29,38,51,.06)}' +
    I + ' .ps-row{display:flex;flex-wrap:wrap;gap:6px;margin:8px 0}' +
    I + ' button{font-size:13px;line-height:1.3;color:#1D2633;background:#F4F6FA;border:1px solid #DCE2EA;border-radius:9px;' +
    'padding:6px 11px;cursor:pointer;margin:0;min-width:0;height:auto;text-transform:none;box-shadow:none}' +
    I + ' button:hover{background:#E8EDF4;border-color:#C9D2DE}' +
    I + ' button:active{background:#DDE4EE}' +
    I + ' button:disabled{color:#A0A9B6;background:#F4F6FA;cursor:default}' +
    I + ' button.ps-primary{color:#fff;font-weight:700;border:1px solid #2F4FA8;' +
    'background:linear-gradient(#5677D6,#3B5FC4 55%,#3456B8);box-shadow:0 2px 0 #2B4794,0 3px 8px rgba(59,95,196,.35)}' +
    I + ' button.ps-primary:hover{background:linear-gradient(#6584DC,#4467CB 55%,#3A5DC0)}' +
    I + ' button.ps-primary:active{box-shadow:0 1px 0 #2B4794;transform:translateY(1px)}' +
    I + ' button.ps-icon{padding:0 10px;min-width:34px;height:32px;line-height:30px;background:transparent;border-color:transparent;color:#1A1F27;font-size:22px;font-weight:800}' +
    I + ' button.ps-icon:hover{background:#DDE4EE}' +
    I + ' input,' + I + ' textarea{font-size:12px;color:#1D2633;background:#fff;border:1px solid #DCE2EA;border-radius:9px;padding:6px 8px;' +
    'outline:none;margin:0;box-shadow:none}' +
    I + ' input:focus,' + I + ' textarea:focus{border-color:#3B5FC4;box-shadow:0 0 0 3px rgba(59,95,196,.15)}' +
    I + ' textarea{width:100%;resize:vertical;display:block}' +
    I + ' .ps-label{font-size:12px;color:#5A6676}' +
    I + ' [data-r="hint"]:empty,' + I + ' [data-r="msg"]:empty,' + I + ' [data-r="blist"]:empty{display:none}' +
    I + ' [data-r="hint"]{font-size:12px;color:#8A5100;background:#FDEFD2;border-radius:9px;padding:6px 9px;margin-bottom:8px}' +
    I + ' [data-r="msg"]{margin:8px 0 0;padding:8px 10px;background:#F4F6FA;border-radius:9px}' +
    I + ' [data-r="blist"]{font-size:12px;margin-top:8px;max-height:40vh;overflow:auto}' +
    I + ' [data-r="foot"]{color:#5A6676;font-size:12px;margin:8px 2px 0}';
  (D.head || D.documentElement).appendChild(css);
  P.innerHTML =
    '<div class="ps-head">' +
    '<span class="ps-title" data-r="title">報廢（減損）｜批次登錄</span>' +
    '<span><button class="ps-icon" data-a="min" title="收合">−</button><button class="ps-icon" data-a="close" title="關閉（清單會保留）">×</button></span></div>' +
    '<div data-r="body">' +
    '<div data-r="hint"></div>' +
    '<div class="ps-card">' +
    '<div data-r="dmrow" style="margin:0 0 8px;display:flex;align-items:center;gap:8px"><span class="ps-label">處理方式（整批相同）</span><select data-r="dm" style="width:140px">' +
    '<option value="">請選擇…</option>' + DM_OPTS.map(function (o) { return '<option>' + o + '</option>'; }).join('') + '</select></div>' +
    '<textarea data-r="bin" placeholder="貼上報廢需求單比對程式「複製登錄清單」的內容；&#10;或自己打，一行一筆：編號 分號&#10;3140101-03 180-185&#10;3140101-03 190,192&#10;（貼上「查當時單號…」的清單會切成查單號）" ' +
    'style="height:96px"></textarea>' +
    '<div class="ps-row"><button data-a="bpaste" title="貼上後自動檢查清單；也可以直接在框裡按 Ctrl+V">從剪貼簿貼上</button>' +
    '<button class="ps-primary" data-a="brun" data-r="brun">開始批次登錄</button><button data-a="bstop">停止</button></div>' +
    '<div class="ps-row" style="margin-bottom:0"><button class="ps-primary" data-a="bcopy">複製結果</button><button data-a="bclear">清空</button></div>' +
    '<textarea data-r="bout" readonly style="display:none;height:60px;font-size:11px;margin-top:8px"></textarea>' +
    '<div data-r="msg"></div>' +
    '<div data-r="blist"></div>' +
    '</div>' +
    '<div data-r="foot"></div>' +
    '</div>';
  (D.body.tagName === 'FRAMESET' ? D.documentElement : D.body).appendChild(P);
  function R(name) { return P.querySelector('[data-r="' + name + '"]'); }
  function say(html, err) { var m = R('msg'); m.innerHTML = html; m.style.color = err ? '#B42318' : '#1D2633'; m.style.background = err ? '#FDE6E3' : '#F4F6FA'; }
  P.addEventListener('click', function (e) {
    var a = e.target.getAttribute && e.target.getAttribute('data-a');
    if (!a) { return; }
    e.preventDefault();
    e.stopPropagation();
    if (a === 'close') { P.style.display = 'none'; }
    else if (a === 'min') {
      var b = R('body'), open = b.style.display === 'none';
      b.style.display = open ? '' : 'none';
      e.target.textContent = open ? '−' : '+';  /* 收合時顯示 +（按了展開），展開時顯示 −（按了收合） */
      e.target.title = open ? '收合' : '展開';
    }
    else if (a === 'bparse') { doParse(); }
    else if (a === 'brun') { if (isLookup(R('bin').value)) { runLookup(); } else { runBatch(); } }
    else if (a === 'bstop') { if (S.busy) { S.stop = true; say('停止中…（這一筆／批做完就停）', false); } }
    else if (a === 'bcopy') { copyResults(); }
    else if (a === 'bclear') {
      if (S.busy) { say('還在登錄中，先按「停止」。', true); return; }
      R('bin').value = ''; readInputs(); syncMode(); S.batch.groups = []; S.batch.look = []; S.batch.kind = ''; saveBatch(); renderBatch(); say('已清空。', false);
    }
    else if (a === 'bpaste') {
      if (navigator.clipboard && navigator.clipboard.readText) {
        navigator.clipboard.readText().then(function (t) { R('bin').value = t; doParse(); }, function () { say('無法讀剪貼簿，請直接在框裡按 Ctrl+V 貼上。', true); });
      } else { say('請直接在框裡按 Ctrl+V 貼上。', true); }
    }
  }, true);
  /* 輸入隨時存起來（換頁、重新點書籤都還在） */
  function onEdit(e) {
    var r = e.target.getAttribute('data-r') || '';
    if (!/^(bin|dm)$/.test(r)) { return; }
    readInputs(); syncMode(); saveBatch();
    /* 清單一改就自動檢查（不用再按「檢查清單」）；登錄中不動 */
    if (r === 'bin' && !S.busy) {
      clearTimeout(S.parseT);
      if (e.type === 'change') { if (R('bin').value.trim()) { doParse(); } }
      else { S.parseT = setTimeout(function () { if (R('bin').value.trim()) { doParse(); } }, 250); }
    }
    if (r === 'dm' && !S.busy && R('bin').value.trim()) { doParse(); }
  }
  P.addEventListener('input', onEdit);
  P.addEventListener('change', onEdit);
  R('bin').value = S.batch.text || '';
  setDm(S.batch.dm || '');
  syncMode();
  renderBatch();
  if (isLookup(S.batch.text)) { say('沿用上次的查單號清單；在「入帳/取消入帳」分頁按「開始查詢」。', false); }
  else {
    say(S.batch.groups.length ? '沿用上次的清單；打開「新增」視窗後按「開始批次登錄」。' :
      '在比對程式按「複製登錄清單」（或「查當時單號…」），再按「從剪貼簿貼上」（或在框裡 Ctrl+V）。', false);
  }
})();
